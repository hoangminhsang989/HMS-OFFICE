//! Rust PresentationML (.pptx / .potx / .ppsx) & legacy .ppt extractor for HMS-PPOINT.

use base64::engine::general_purpose::STANDARD as B64;
use base64::Engine;
use quick_xml::events::Event;
use serde::{Deserialize, Serialize};
use std::borrow::Cow;
use std::collections::hash_map::DefaultHasher;
use std::collections::HashMap;
use std::fs::{self, File};
use std::hash::{Hash, Hasher};
use std::io::{Cursor, Read, Write};
use std::path::Path;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

use crate::ppt_frame::{self, PptFrame};
use crate::ppt_inherit::{self, clean, Deck};
use crate::ppt_keep::{self, PptGroup, PptTemplatePart};
use crate::ppt_look::{self, PptBackdrop, PptLook};
use crate::ppt_object::{self, PptObject};
use crate::xml_util::{media_types, parse_attr, Node, Reader};

const EMU_PER_PT: f64 = 12700.0;

/// PowerPoint 16 Per-Point / Per-Slice chart override (`<c:dPt><c:idx .../><c:explosion .../><c:spPr>...`).
#[derive(Debug, Clone, Serialize, Deserialize, Default, PartialEq, Eq)]
pub struct PptChartDataPoint {
    #[serde(default)]
    pub idx: u32,
    #[serde(default)]
    pub fill_color: String,
    #[serde(default)]
    pub explosion: u32,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct PptChartSeries {
    #[serde(default)]
    pub name: String,
    #[serde(default)]
    pub values: Vec<f64>,
    #[serde(default)]
    pub color: String,
    /// PowerPoint 16 Smooth Line/Scatter curve (<c:smooth val="1"/>)
    #[serde(default)]
    pub smooth: bool,
    /// PowerPoint 16 Combo Chart per-series override: "", "line", "line_markers", "bar"
    #[serde(default)]
    pub chart_type: String,
    /// PowerPoint 16 Combo Chart Secondary Axis placement (`AxisGroup = xlSecondary`)
    #[serde(default)]
    pub secondary_axis: bool,
    /// PowerPoint 16 Bubble/Scatter explicit numeric X coordinates (`<c:xVal>`)
    #[serde(default)]
    pub x_values: Vec<f64>,
    /// PowerPoint 16 Bubble Chart bubble sizes (`<c:bubbleSize>`)
    #[serde(default)]
    pub bubble_sizes: Vec<f64>,
    /// PowerPoint 16 Per-slice/per-point custom color & explosion overrides (`<c:dPt>`)
    #[serde(default)]
    pub data_points: Vec<PptChartDataPoint>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct PptChartData {
    /// "bar", "bar_h", "bar_stacked", "bar_percent", "bar_h_stacked", "bar_h_percent", "line", "line_markers", "area", "area_stacked", "area_percent", "scatter", "radar", "pie", or "doughnut"
    #[serde(default = "default_chart_type")]
    pub chart_type: String,
    #[serde(default)]
    pub title: String,
    #[serde(default)]
    pub categories: Vec<String>,
    #[serde(default)]
    pub series: Vec<PptChartSeries>,
    /// Show numeric value labels on chart series (<c:dLbls><c:showVal val="1"/></c:dLbls>)
    #[serde(default)]
    pub show_data_labels: bool,
    /// PowerPoint 16 chart legend position: "", "b" (bottom), "t" (top), "l" (left), "r" (right), or "none"
    #[serde(default)]
    pub legend_pos: String,
    /// Optional PowerPoint 16 Category Axis title (<c:catAx><c:title>)
    #[serde(default)]
    pub cat_axis_title: String,
    /// Optional PowerPoint 16 Value Axis title (<c:valAx><c:title>)
    #[serde(default)]
    pub val_axis_title: String,
    /// PowerPoint 16 Chart Trendline type on series 0: "", "linear", "exp", "log", "poly", "power", "movingAvg"
    #[serde(default)]
    pub trendline_type: String,
    /// Show PowerPoint 16 Chart Data Table beneath plot area (<c:dTable>)
    #[serde(default)]
    pub show_data_table: bool,
    /// Show PowerPoint 16 Value Axis minor gridlines (<c:minorGridlines/>)
    #[serde(default)]
    pub minor_gridlines: bool,
    /// PowerPoint 16 Bar/Column chart Gap Width percent 0..=500 (<c:gapWidth val="80"/>; 0 = default 150)
    #[serde(default)]
    pub gap_width: u32,
    /// PowerPoint 16 Bar/Column series Overlap percent -100..=100 (<c:overlap val="25"/>)
    #[serde(default)]
    pub overlap: Option<i32>,
    /// PowerPoint 16 Value Axis minimum bound (<c:valAx><c:scaling><c:min val="..."/></c:scaling>)
    #[serde(default)]
    pub val_min: Option<f64>,
    /// PowerPoint 16 Value Axis maximum bound (<c:valAx><c:scaling><c:max val="..."/></c:scaling>)
    #[serde(default)]
    pub val_max: Option<f64>,
    /// PowerPoint 16 Value Axis major grid/tick unit (<c:valAx><c:majorUnit val="..."/>)
    #[serde(default)]
    pub val_major_unit: Option<f64>,
    /// PowerPoint 16 Value Axis number format code (<c:numFmt formatCode="#,##0" sourceLinked="0"/>)
    #[serde(default)]
    pub val_num_fmt: String,
    /// PowerPoint 16 Pie chart uniform slice explosion percent 0..=400 (<c:ser><c:explosion val="18"/>)
    #[serde(default)]
    pub pie_explosion: u32,
    /// PowerPoint 16 Logarithmic value axis base (>= 2.0, e.g. 10.0 -> <c:logBase val="10"/>)
    #[serde(default)]
    pub val_log_base: Option<f64>,
    /// PowerPoint 16 Reversed value axis orientation (<c:orientation val="maxMin"/>)
    #[serde(default)]
    pub val_reverse_order: bool,
    /// PowerPoint 16 Display empty cells policy: "", "gap", "zero", "span" (<c:dispBlanksAs val="..."/>)
    #[serde(default)]
    pub disp_blanks_as: String,
    /// PowerPoint 16 Error bars direction type on primary series: "", "both", "plus", "minus"
    #[serde(default)]
    pub err_bar_type: String,
    /// PowerPoint 16 Error bars value mode: "", "fixedVal", "percentage", "stdDev", "stdErr"
    #[serde(default)]
    pub err_bar_val_type: String,
    /// PowerPoint 16 Error bars magnitude (e.g. 10.0 for 10% or fixed units)
    #[serde(default)]
    pub err_bar_val: f64,
    /// PowerPoint 16 Chart Data Labels extended options (`<c:dLbls>`)
    #[serde(default)]
    pub data_label_show_cat_name: bool,
    #[serde(default)]
    pub data_label_show_ser_name: bool,
    #[serde(default)]
    pub data_label_show_percent: bool,
    #[serde(default)]
    pub data_label_show_leader_lines: bool,
    /// PowerPoint 16 Data Label position: "", "ctr", "inEnd", "inBase", "outEnd", "bestFit" (`<c:dLblPos val="..."/>`)
    #[serde(default)]
    pub data_label_pos: String,
    /// PowerPoint 16 Doughnut chart hole size percent 10..=90 (`<c:holeSize val="65"/>`; 0 = default 50)
    #[serde(default)]
    pub doughnut_hole_size: u32,
    /// PowerPoint 16 Pie/Doughnut first slice angle degrees 0..=360 (`<c:firstSliceAng val="90"/>`; 0 = default)
    #[serde(default)]
    pub pie_first_slice_ang: u32,
    /// PowerPoint 16 Axis major tick mark style: "", "in", "out", "cross", "none" (`<c:majorTickMark val="..."/>`)
    #[serde(default)]
    pub major_tick_mark: String,
    /// PowerPoint 16 Axis minor tick mark style: "", "in", "out", "cross", "none" (`<c:minorTickMark val="..."/>`)
    #[serde(default)]
    pub minor_tick_mark: String,
    /// PowerPoint 16 Line/Area chart vertical drop lines (`<c:dropLines/>`)
    #[serde(default)]
    pub drop_lines: bool,
    /// PowerPoint 16 Line chart high-low connectors (`<c:hiLowLines/>`)
    #[serde(default)]
    pub hi_low_lines: bool,
    /// PowerPoint 16 Line chart up/down bars between first & last series (`<c:upDownBars><c:gapWidth val="..."/></c:upDownBars>`)
    #[serde(default)]
    pub up_down_bars: bool,
    /// PowerPoint 16 Up/Down bars gap width percent 0..=500 (0 = default 150)
    #[serde(default)]
    pub up_down_gap_width: u32,
    /// PowerPoint 16 Trendline forward forecast periods (`<c:forward val="..."/>`)
    #[serde(default)]
    pub trendline_forward: f64,
    /// PowerPoint 16 Trendline backward forecast periods (`<c:backward val="..."/>`)
    #[serde(default)]
    pub trendline_backward: f64,
    /// PowerPoint 16 Trendline fixed Y-intercept (`<c:intercept val="..."/>`)
    #[serde(default)]
    pub trendline_intercept: Option<f64>,
    /// PowerPoint 16 Moving-Average Trendline period >= 2 (`<c:period val="..."/>`)
    #[serde(default)]
    pub trendline_period: u32,
    /// PowerPoint 16 Chart 3D View (`<c:view3D>` + `<c:floor>/<c:sideWall>/<c:backWall>` + `<c:bar3DChart>`)
    #[serde(default)]
    pub view_3d: bool,
    /// PowerPoint 16 3D View X rotation / Elevation degrees -90..=90 (`<c:rotX val="20"/>`)
    #[serde(default)]
    pub view_3d_rot_x: i32,
    /// PowerPoint 16 3D View Y rotation degrees 0..=360 (`<c:rotY val="30"/>`)
    #[serde(default)]
    pub view_3d_rot_y: i32,
    /// PowerPoint 16 3D View Perspective 0..=240 (`<c:perspective val="24"/>`)
    #[serde(default)]
    pub view_3d_perspective: u32,
    /// PowerPoint 16 3D View Right-Angle Axes (`<c:rAngAx val="0|1"/>`)
    #[serde(default)]
    pub view_3d_right_angle_axes: bool,
    /// PowerPoint 16 3D Bar/Column Chart shape: "", "box", "cylinder", "cone", "coneToMax", "pyramid", "pyramidToMax" (`<c:shape val="..."/>`)
    #[serde(default)]
    pub bar_shape: String,
    /// PowerPoint 16 3D Chart gap depth percent 0..=500 (`<c:gapDepth val="180"/>`; 0 = omit)
    #[serde(default)]
    pub gap_depth: u32,
    /// PowerPoint 16 Value Axis Display Units: "", "hundreds", "thousands", "millions", "billions", "trillions" (`<c:dispUnits><c:builtInUnit val="..."/>`)
    #[serde(default)]
    pub display_units: String,
    /// PowerPoint 16 Stacked Bar/Column Series Lines (`<c:serLines/>`)
    #[serde(default)]
    pub series_lines: bool,
    /// PowerPoint 16 Show Data Labels Over Maximum (`<c:showDLblsOverMax val="1"/>`)
    #[serde(default)]
    pub show_dlbls_over_max: bool,
    /// PowerPoint 16 Category Axis Crossing Policy: "", "autoZero", "min", "max" (`<c:catAx><c:crosses val="..."/>`)
    #[serde(default)]
    pub cat_axis_crosses: String,
    /// PowerPoint 16 Value Axis Crossing Policy: "", "autoZero", "min", "max" (`<c:valAx><c:crosses val="..."/>`)
    #[serde(default)]
    pub val_axis_crosses: String,
    /// PowerPoint 16 Value Axis Cross Between: "", "between", "midCat" (`<c:valAx><c:crossBetween val="..."/>`)
    #[serde(default)]
    pub val_axis_cross_between: String,
    /// PowerPoint 16 Combo Chart Secondary Value Axis title (`<c:valAx><c:axPos val="r"/><c:title>...`)
    #[serde(default)]
    pub secondary_val_axis_title: String,
    /// PowerPoint 16 Bubble Chart scale percent 0..=300 (`<c:bubbleScale val="80"/>`; 0 = default 100)
    #[serde(default)]
    pub bubble_scale: u32,
    /// PowerPoint 16 Bubble Chart show negative bubbles (`<c:showNegBubbles val="1"/>`)
    #[serde(default)]
    pub show_neg_bubbles: bool,
    /// PowerPoint 16 Bubble Chart size representation: "", "area", "w" (`<c:sizeRepresents val="w"/>`)
    #[serde(default)]
    pub bubble_size_represents: String,
    /// PowerPoint 16 Bubble Chart 3D shading (`<c:bubble3D val="1"/>`)
    #[serde(default)]
    pub bubble_3d: bool,
    /// PowerPoint 16 Pie-of-Pie / Bar-of-Pie split criterion: "", "pos", "val", "percent", "auto" (`<c:splitType val="..."/>`)
    #[serde(default)]
    pub of_pie_split_type: String,
    /// PowerPoint 16 Pie-of-Pie / Bar-of-Pie split position/threshold (`<c:splitPos val="2"/>`)
    #[serde(default)]
    pub of_pie_split_pos: f64,
    /// PowerPoint 16 Pie-of-Pie / Bar-of-Pie second plot size percent 5..=200 (`<c:secondPieSize val="75"/>`)
    #[serde(default)]
    pub of_pie_second_size: u32,
    /// PowerPoint 16 Pie-of-Pie / Bar-of-Pie custom secondary slice indices (`<c:splitType val="cust"/><c:custSplit><c:secondPiePt val="..."/>`)
    #[serde(default)]
    pub of_pie_custom_split_pts: Vec<u32>,
}

fn default_chart_type() -> String {
    "bar".to_string()
}

impl Default for PptChartData {
    fn default() -> Self {
        Self {
            chart_type: default_chart_type(),
            title: String::new(),
            categories: Vec::new(),
            series: Vec::new(),
            show_data_labels: false,
            legend_pos: String::new(),
            cat_axis_title: String::new(),
            val_axis_title: String::new(),
            trendline_type: String::new(),
            show_data_table: false,
            minor_gridlines: false,
            gap_width: 0,
            overlap: None,
            val_min: None,
            val_max: None,
            val_major_unit: None,
            val_num_fmt: String::new(),
            pie_explosion: 0,
            val_log_base: None,
            val_reverse_order: false,
            disp_blanks_as: String::new(),
            err_bar_type: String::new(),
            err_bar_val_type: String::new(),
            err_bar_val: 0.0,
            data_label_show_cat_name: false,
            data_label_show_ser_name: false,
            data_label_show_percent: false,
            data_label_show_leader_lines: false,
            data_label_pos: String::new(),
            doughnut_hole_size: 0,
            pie_first_slice_ang: 0,
            major_tick_mark: String::new(),
            minor_tick_mark: String::new(),
            drop_lines: false,
            hi_low_lines: false,
            up_down_bars: false,
            up_down_gap_width: 0,
            trendline_forward: 0.0,
            trendline_backward: 0.0,
            trendline_intercept: None,
            trendline_period: 0,
            view_3d: false,
            view_3d_rot_x: 0,
            view_3d_rot_y: 0,
            view_3d_perspective: 0,
            view_3d_right_angle_axes: false,
            bar_shape: String::new(),
            gap_depth: 0,
            display_units: String::new(),
            series_lines: false,
            show_dlbls_over_max: false,
            cat_axis_crosses: String::new(),
            val_axis_crosses: String::new(),
            val_axis_cross_between: String::new(),
            secondary_val_axis_title: String::new(),
            bubble_scale: 0,
            show_neg_bubbles: false,
            bubble_size_represents: String::new(),
            bubble_3d: false,
            of_pie_split_type: String::new(),
            of_pie_split_pos: 0.0,
            of_pie_second_size: 0,
            of_pie_custom_split_pts: Vec::new(),
        }
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct PptElement {
    pub id: String,
    /// "textbox", "rect", "roundRect", "ellipse", "triangle", "diamond", "rightArrow", "star5", "line", "image", "table", "chart"
    pub kind: String,
    pub x_pt: f64,
    pub y_pt: f64,
    pub w_pt: f64,
    pub h_pt: f64,
    #[serde(default)]
    pub text: String,
    #[serde(default = "default_font")]
    pub font_family: String,
    #[serde(default = "default_font_size")]
    pub font_size_pt: f64,
    #[serde(default)]
    pub bold: bool,
    #[serde(default)]
    pub italic: bool,
    #[serde(default)]
    pub underline: bool,
    #[serde(default)]
    pub strike: bool,
    /// All-caps display formatting (<a:rPr cap="all"/>) without mutating underlying text
    #[serde(default)]
    pub all_caps: bool,
    /// Character spacing / tracking in points (<a:rPr spc="300"/> in 1/100 pt)
    #[serde(default)]
    pub char_spacing_pt: f64,
    #[serde(default = "default_text_color")]
    pub text_color: String,
    #[serde(default)]
    pub align: String,
    /// Vertical text anchor: "", "top", "middle", "bottom" (<a:bodyPr anchor="t|ctr|b"/>)
    #[serde(default)]
    pub vertical_align: String,
    /// Paragraph line spacing multiplier (1.0 = single, 1.5 = 1.5x -> <a:lnSpc><a:spcPct val="150000"/></a:lnSpc>)
    #[serde(default = "default_line_spacing")]
    pub line_spacing: f64,
    /// Paragraph space before in points (<a:spcBef><a:spcPts val="800"/></a:spcBef>)
    #[serde(default)]
    pub space_before_pt: f64,
    /// Paragraph space after in points (<a:spcAft><a:spcPts val="1200"/></a:spcAft>)
    #[serde(default)]
    pub space_after_pt: f64,
    /// Paragraph list mode: "", "bullet" (<a:buChar>), or "numbered" (<a:buAutoNum type="arabicPeriod"/>)
    #[serde(default)]
    pub list_kind: String,
    #[serde(default)]
    pub fill_color: String,
    /// Shape fill opacity 0.05..=1.0 (<a:alpha val="..."/> inside <a:solidFill>)
    #[serde(default = "default_fill_opacity")]
    pub fill_opacity: f64,
    #[serde(default)]
    pub stroke_color: String,
    #[serde(default = "default_stroke_pt")]
    pub stroke_pt: f64,
    /// Stroke dash style: "", "dash", "dot" (<a:prstDash val="..."/>)
    #[serde(default)]
    pub stroke_dash: String,
    /// Outer drop shadow (<a:effectLst><a:outerShdw .../></a:effectLst>)
    #[serde(default)]
    pub shadow: bool,
    #[serde(default)]
    pub image_name: String,
    #[serde(default)]
    pub table_rows: Vec<Vec<String>>,
    /// Entrance animation: "", "fade", "fly", "zoom"
    #[serde(default)]
    pub animation: String,
    /// Rotation angle in degrees (DrawingML <a:xfrm rot="..."> in 60,000ths of a degree)
    #[serde(default)]
    pub rotation_deg: f64,
    /// Horizontal mirror flip (<a:xfrm flipH="1">)
    #[serde(default)]
    pub flip_h: bool,
    /// Vertical mirror flip (<a:xfrm flipV="1">)
    #[serde(default)]
    pub flip_v: bool,
    /// Optional external hyperlink URL (<a:hlinkClick r:id="..."/> inside <p:cNvPr>)
    #[serde(default)]
    pub hyperlink: String,
    /// Optional shape gradient end hex color (<a:gradFill> inside <p:spPr>)
    #[serde(default)]
    pub fill_gradient_end: String,
    /// Shape linear gradient angle in degrees (default 90.0 -> <a:lin ang="5400000"/>)
    #[serde(default = "default_grad_angle")]
    pub fill_gradient_angle_deg: f64,
    /// Text drop shadow (<a:effectLst><a:outerShdw .../></a:effectLst> inside <a:rPr>)
    #[serde(default)]
    pub text_shadow: bool,
    /// Multi-column text layout (1..=3 -> <a:bodyPr numCol="N" spcCol="228600"/>)
    #[serde(default = "default_text_cols")]
    pub text_columns: u8,
    /// Connector/line end arrowhead (<a:ln><a:tailEnd type="triangle"/></a:ln>)
    #[serde(default)]
    pub end_arrow: bool,
    /// Connector/line start arrowhead (<a:ln><a:headEnd type="triangle"/></a:ln>)
    #[serde(default)]
    pub start_arrow: bool,
    /// Rounded rectangle corner radius percent 0..=50 (<a:avLst><a:gd name="adj" fmla="val ..."/></a:avLst>; 0 = default)
    #[serde(default)]
    pub corner_radius_pct: f64,
    /// Text box inner margins in points (<a:bodyPr lIns/rIns/tIns/bIns="..."/>; 0 = PowerPoint default)
    #[serde(default)]
    pub margin_left_pt: f64,
    #[serde(default)]
    pub margin_right_pt: f64,
    #[serde(default)]
    pub margin_top_pt: f64,
    #[serde(default)]
    pub margin_bottom_pt: f64,
    /// Optional PowerPoint 16 native DrawingML chart data (kind == "chart" -> ppt/charts/chartN.xml)
    #[serde(default)]
    pub chart: Option<PptChartData>,
    /// Optional PowerPoint 16 Accessibility Alt-Text persisted in <p:cNvPr descr="..."/>
    #[serde(default)]
    pub alt_text: String,
    /// PowerPoint 16 Shape Glow color hex (e.g. "#185ABD" -> <a:effectLst><a:glow rad="..."><a:srgbClr .../></a:glow>)
    #[serde(default)]
    pub glow_color: String,
    /// PowerPoint 16 Shape Glow radius in points (e.g. 8.0 -> rad="101600" EMUs; 0 = off)
    #[serde(default)]
    pub glow_radius_pt: f64,
    /// PowerPoint 16 Shape Soft Edges radius in points (<a:softEdge rad="..."/>; 0 = off)
    #[serde(default)]
    pub soft_edge_pt: f64,
    /// PowerPoint 16 Shape Reflection effect (<a:reflection .../> inside <a:effectLst>)
    #[serde(default)]
    pub reflection: bool,
    /// PowerPoint 16 Shape 3D Top Bevel preset: "", "circle", "relaxedInset", "softRound", "convex", "slope", "angle", "cross"
    #[serde(default)]
    pub bevel_preset: String,
    /// PowerPoint 16 Shape 3D Bevel width in points (default 6.0pt when preset set)
    #[serde(default)]
    pub bevel_width_pt: f64,
    /// PowerPoint 16 Shape 3D Bevel height in points (default 3.0pt when preset set)
    #[serde(default)]
    pub bevel_height_pt: f64,
    /// PowerPoint 16 Text AutoFit mode: "", "none" (<a:noAutofit/>), "shrink" (<a:normAutofit/>), "resize" (<a:spAutoFit/>)
    #[serde(default)]
    pub text_autofit: String,
    /// PowerPoint 16 Vertical text orientation: "", "vert", "vert270", "eaVert" (<a:bodyPr vert="..."/>)
    #[serde(default)]
    pub text_vertical: String,
    /// PowerPoint 16 Mouse-Over Action Setting (<a:hlinkHover>): "", "nextslide", "previousslide", "firstslide", "lastslide", "endshow", "#slideN", or external URL
    #[serde(default)]
    pub hover_action: String,
    /// PowerPoint 16 Mouse-Over Action Tooltip (<a:hlinkHover tooltip="..."/>)
    #[serde(default)]
    pub hover_tooltip: String,
    /// PowerPoint 16 WordArt Preset Text Warp (<a:bodyPr><a:prstTxWarp prst="..."><a:avLst/></a:prstTxWarp>)
    #[serde(default)]
    pub text_warp: String,
    /// PowerPoint 16 Lock Aspect Ratio on pictures (<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>)
    #[serde(default)]
    pub lock_aspect_ratio: bool,
    /// PowerPoint 16 Picture Source Crop fractions 0.0..=0.49 (<a:srcRect l="..." t="..." r="..." b="..."/> in 1/1000ths of %)
    #[serde(default)]
    pub crop_left: f64,
    #[serde(default)]
    pub crop_top: f64,
    #[serde(default)]
    pub crop_right: f64,
    #[serde(default)]
    pub crop_bottom: f64,
    /// PowerPoint 16 Picture Grayscale effect (`<a:blip ...><a:grayscl/></a:blip>`)
    #[serde(default)]
    pub img_grayscale: bool,
    /// PowerPoint 16 Picture Black-and-White biLevel threshold percent 1..=100 (`<a:biLevel thresh="50000"/>`; 0 = off)
    #[serde(default)]
    pub img_bilevel_thresh: u32,
    /// PowerPoint 16 Picture Luminance brightness offset percent -100..=100 (`<a:lum bright="20000"/>`)
    #[serde(default)]
    pub img_brightness_pct: i32,
    /// PowerPoint 16 Picture Luminance contrast offset percent -100..=100 (`<a:lum contrast="16000"/>`)
    #[serde(default)]
    pub img_contrast_pct: i32,
    /// PowerPoint 16 Compound Line Type (`<a:ln cmpd="...">`: "", "sng", "dbl", "thickThin", "thinThick", "tri")
    #[serde(default)]
    pub stroke_compound: String,
    /// PowerPoint 16 Line Cap Type (`<a:ln cap="...">`: "", "flat", "rnd", "sq")
    #[serde(default)]
    pub stroke_cap: String,
    /// PowerPoint 16 Custom Bullet Color hex (`<a:buClr><a:srgbClr val="..."/></a:buClr>`)
    #[serde(default)]
    pub bullet_color: String,
    /// PowerPoint 16 Custom Bullet Relative Size percent 25..=400 (`<a:buSzPct val="135000"/>`; 0 = default)
    #[serde(default)]
    pub bullet_size_pct: u32,
    /// PowerPoint 16 Shape Pattern Fill preset (`<a:pattFill prst="wdDnDiag|dnDiag|smGrid|ltHorz|pct20|..."/>`)
    #[serde(default)]
    pub fill_pattern: String,
    /// PowerPoint 16 Shape Pattern Fill foreground hex color (`<a:fgClr><a:srgbClr val="..."/></a:fgClr>`)
    #[serde(default)]
    pub fill_pattern_fg: String,
    /// PowerPoint 16 Shape Pattern Fill background hex color (`<a:bgClr><a:srgbClr val="..."/></a:bgClr>`)
    #[serde(default)]
    pub fill_pattern_bg: String,
    /// PowerPoint 16 Shape Inner Shadow (`<a:effectLst><a:innerShdw .../></a:effectLst>`)
    #[serde(default)]
    pub inner_shadow: bool,
    /// PowerPoint 16 Line Join Style inside `<a:ln>`: "", "round" (`<a:round/>`), "bevel" (`<a:bevel/>`), "miter" (`<a:miter lim="800000"/>`)
    #[serde(default)]
    pub stroke_join: String,
    /// PowerPoint 16 Picture Set Transparent Color hex (`<a:blip><a:clrChange>...`)
    #[serde(default)]
    pub img_transparent_color: String,
    /// PowerPoint 16 Paragraph Right-to-Left text direction (`<a:pPr ... rtl="1"/>`)
    #[serde(default)]
    pub rtl: bool,
    /// PowerPoint 16 Text Run Highlight hex color (`<a:rPr>...<a:highlight><a:srgbClr val="FFFF00"/></a:highlight>`)
    #[serde(default)]
    pub text_highlight: String,
    /// PowerPoint 16 Text Run Baseline Offset percent -100..=100 (`baseline="30000"` superscript / `"-25000"` subscript)
    #[serde(default)]
    pub text_baseline_pct: i32,
    /// PowerPoint 16 Small Caps (`<a:rPr cap="small"/>`)
    #[serde(default)]
    pub small_caps: bool,
    /// PowerPoint 16 Double Strikethrough (`<a:rPr strike="dblStrike"/>`)
    #[serde(default)]
    pub double_strike: bool,
    /// PowerPoint 16 Extended Underline Style (`"", "sng", "dbl", "wavy", "dash", "dotted", "heavy", "wavyDbl"`)
    #[serde(default)]
    pub underline_style: String,
    /// PowerPoint 16 Disable Text Frame Word Wrap (`<a:bodyPr wrap="none"/>`)
    #[serde(default)]
    pub text_no_wrap: bool,
    /// PowerPoint 16 Paragraph Custom Tab Stops (`<a:pPr><a:tabLst><a:tab pos="..." algn="..."/></a:tabLst></a:pPr>`)
    #[serde(default)]
    pub tab_stops: Vec<PptTabStop>,
    /// PowerPoint 16 Hidden shape flag (`<p:cNvPr ... hidden="1"/>`)
    #[serde(default)]
    pub hidden: bool,
    /// PowerPoint 16 Text Outline color hex (`<a:rPr><a:ln w="..."><a:solidFill><a:srgbClr val="..."/></a:solidFill></a:ln>`)
    #[serde(default)]
    pub text_outline_color: String,
    /// PowerPoint 16 Text Outline width in points (default 1.0pt when text_outline_color set)
    #[serde(default)]
    pub text_outline_pt: f64,
    /// PowerPoint 16 Text Glow color hex (`<a:rPr><a:effectLst><a:glow rad="..."><a:srgbClr val="..."/></a:glow></a:effectLst>`)
    #[serde(default)]
    pub text_glow_color: String,
    /// PowerPoint 16 Text Glow radius in points (e.g. 8.0 -> rad="101600" EMUs; 0 = off)
    #[serde(default)]
    pub text_glow_radius_pt: f64,
    /// PowerPoint 16 Paragraph Left Margin / Indent in points (`<a:pPr marL="EMU"/>`; 0 = default)
    #[serde(default)]
    pub para_left_indent_pt: f64,
    /// PowerPoint 16 Paragraph First-Line / Hanging Indent in points (`<a:pPr indent="EMU"/>`; 0 = default)
    #[serde(default)]
    pub para_first_line_indent_pt: f64,
    /// PowerPoint 16 Paragraph Default Tab Size in points (`<a:pPr defTabSz="EMU"/>`; 0 = default)
    #[serde(default)]
    pub para_def_tab_sz_pt: f64,
    /// PowerPoint 16 Numbered list starting value (`<a:buAutoNum type="arabicPeriod" startAt="N"/>`; 0/1 = default 1)
    #[serde(default)]
    pub bullet_start_at: u32,
    /// PowerPoint 16 Custom Bullet glyph character (`<a:buChar char="..."/>`; empty = default "•")
    #[serde(default)]
    pub bullet_char: String,
    /// PowerPoint 16 Keep text upright when shape rotates (`<a:bodyPr upright="1" .../>`)
    #[serde(default)]
    pub text_upright: bool,
    /// PowerPoint 16 Start arrowhead shape: "", "triangle", "stealth", "diamond", "oval", "arrow" (`<a:headEnd type="..."/>`)
    #[serde(default)]
    pub start_arrow_type: String,
    /// PowerPoint 16 Start arrowhead width: "", "sm", "med", "lg" (`<a:headEnd w="..."/>`)
    #[serde(default)]
    pub start_arrow_w: String,
    /// PowerPoint 16 Start arrowhead length: "", "sm", "med", "lg" (`<a:headEnd len="..."/>`)
    #[serde(default)]
    pub start_arrow_len: String,
    /// PowerPoint 16 End arrowhead shape: "", "triangle", "stealth", "diamond", "oval", "arrow" (`<a:tailEnd type="..."/>`)
    #[serde(default)]
    pub end_arrow_type: String,
    /// PowerPoint 16 End arrowhead width: "", "sm", "med", "lg" (`<a:tailEnd w="..."/>`)
    #[serde(default)]
    pub end_arrow_w: String,
    /// PowerPoint 16 End arrowhead length: "", "sm", "med", "lg" (`<a:tailEnd len="..."/>`)
    #[serde(default)]
    pub end_arrow_len: String,
    /// PowerPoint 16 Text Fill Opacity 0.05..=1.0 (`<a:rPr><a:solidFill><a:srgbClr ...><a:alpha val="..."/></a:srgbClr></a:solidFill>`)
    #[serde(default = "default_fill_opacity")]
    pub text_opacity: f64,
    /// PowerPoint 16 Custom Bullet Font typeface (`<a:buFont typeface="..."/>`; empty = "Arial")
    #[serde(default)]
    pub bullet_font: String,
    /// PowerPoint 16 3D Extrusion Depth in points (`<a:sp3d extrusionH="EMU"/>`; 0 = off)
    #[serde(default)]
    pub extrusion_pt: f64,
    /// PowerPoint 16 3D Contour Width in points (`<a:sp3d contourW="EMU"/>`; 0 = off)
    #[serde(default)]
    pub contour_pt: f64,
    /// PowerPoint 16 3D Preset Material (`<a:sp3d prstMaterial="..."/>`: "", "plastic", "metal", "matte", "warmMatte", "dkEdge", "softEdge", "flat", "powder", "translucentPowder", "clear", "legacyMetal", "legacyMatte", "legacyPlastic", "legacyWireframe")
    #[serde(default)]
    pub material_preset: String,
    /// PowerPoint 16 Table Total / Last Row emphasis (`<a:tblPr lastRow="1"/>`)
    #[serde(default)]
    pub table_last_row: bool,
    /// PowerPoint 16 Table First Column emphasis (`<a:tblPr firstCol="1"/>`)
    #[serde(default)]
    pub table_first_col: bool,
    /// PowerPoint 16 Table Last Column emphasis (`<a:tblPr lastCol="1"/>`)
    #[serde(default)]
    pub table_last_col: bool,
    /// PowerPoint 16 Table Vertical Banding (`<a:tblPr bandCol="1"/>`)
    #[serde(default)]
    pub table_band_col: bool,
    /// PowerPoint 16 3D Camera preset (`<a:scene3d><a:camera prst="...">`)
    #[serde(default)]
    pub camera_preset: String,
    /// PowerPoint 16 3D Camera rotation latitude/longitude/revolution in degrees (1/60,000 deg in `<a:rot lat="..." lon="..." rev="..."/>`)
    #[serde(default)]
    pub camera_rot_lat_deg: f64,
    #[serde(default)]
    pub camera_rot_lon_deg: f64,
    #[serde(default)]
    pub camera_rot_rev_deg: f64,
    /// PowerPoint 16 3D Lighting Rig (`<a:lightRig rig="..." dir="..."/>`)
    #[serde(default)]
    pub light_rig: String,
    #[serde(default)]
    pub light_dir: String,
    /// PowerPoint 16 3D Bottom Bevel (`<a:sp3d><a:bevelB w="..." h="..." prst="..."/>`)
    #[serde(default)]
    pub bevel_bottom_preset: String,
    #[serde(default)]
    pub bevel_bottom_width_pt: f64,
    #[serde(default)]
    pub bevel_bottom_height_pt: f64,
    /// PowerPoint 16 Numbered list scheme (`<a:buAutoNum type="..."/>`; empty = "arabicPeriod")
    #[serde(default)]
    pub bullet_num_type: String,
    /// PowerPoint 16 Paragraph Right Margin / Indent in points (`<a:pPr marR="EMU"/>`; 0 = default)
    #[serde(default)]
    pub para_right_indent_pt: f64,
    /// PowerPoint 16 Picture Duotone tint colors (`<a:blip><a:duotone><a:srgbClr val="DARK"/><a:srgbClr val="LIGHT"/></a:duotone>`)
    #[serde(default)]
    pub img_duotone_dark: String,
    #[serde(default)]
    pub img_duotone_light: String,
    /// PowerPoint 16 Picture Blur radius in points (`<a:blip><a:blur rad="EMU"/></a:blip>`; 0 = off)
    #[serde(default)]
    pub img_blur_pt: f64,
    /// PowerPoint 16 3D Extrusion Color hex (`<a:sp3d><a:extrusionClr><a:srgbClr val="..."/></a:extrusionClr>`)
    #[serde(default)]
    pub extrusion_color: String,
    /// PowerPoint 16 3D Contour Color hex (`<a:sp3d><a:contourClr><a:srgbClr val="..."/></a:contourClr>`)
    #[serde(default)]
    pub contour_color: String,
    /// PowerPoint 16 Gradient Fill path type: "" / "linear", "circle" (radial), "rect", "shape"
    #[serde(default)]
    pub fill_gradient_type: String,
    /// PowerPoint 16 Optional 3rd middle gradient stop hex color (`<a:gs pos="...">`)
    #[serde(default)]
    pub fill_gradient_mid_color: String,
    /// PowerPoint 16 Optional middle gradient stop fraction 0.05..=0.95 (0.0 = default 0.5)
    #[serde(default)]
    pub fill_gradient_mid_pos: f64,
    /// PowerPoint 16 Paragraph outline indent level 0..=8 (`<a:pPr lvl="N"/>`; COM IndentLevel = lvl + 1)
    #[serde(default)]
    pub para_indent_level: u8,
    /// PowerPoint 16 Shape Click Show-Jump Action: "", "nextslide", "previousslide", "firstslide", "lastslide", "endshow"
    #[serde(default)]
    pub click_action: String,
    /// PowerPoint 16 Shape Click Action / Hyperlink Tooltip (`<a:hlinkClick tooltip="..."/>`)
    #[serde(default)]
    pub click_tooltip: String,
    /// PowerPoint 16 Horizontal Text Anchor Center (`<a:bodyPr anchorCtr="1"/>`)
    #[serde(default)]
    pub text_anchor_ctr: bool,
    /// PowerPoint 16 NormAutofit Font Scale percentage 1..=100 (`<a:normAutofit fontScale="80000"/>`; 0 = default)
    #[serde(default)]
    pub autofit_font_scale_pct: f64,
    /// PowerPoint 16 NormAutofit Line Spacing Reduction percentage 0..=100 (`<a:normAutofit lnSpcReduction="20000"/>`; 0 = default)
    #[serde(default)]
    pub autofit_ln_spc_reduction_pct: f64,
    /// PowerPoint 16 Text Run Kerning threshold in points (`<a:rPr kern="1200"/>` for 12pt; 0 = off)
    #[serde(default)]
    pub kern_pt: f64,
    /// PowerPoint 16 Absolute Bullet Size in points (`<a:buSzPts val="1800"/>` for 18pt; 0 = off)
    #[serde(default)]
    pub bullet_size_pt: f64,
    /// PowerPoint 16 Custom Stroke Dash Stops `[(dash_pct, space_pct)]` (`<a:custDash><a:ds d="400000" sp="200000"/></a:custDash>`)
    #[serde(default)]
    pub stroke_custom_dash: Vec<(u32, u32)>,
    /// PowerPoint 16 Text Body Rotation degrees (`<a:bodyPr rot="...">` in 60,000ths deg)
    #[serde(default)]
    pub text_body_rot_deg: f64,
    /// PowerPoint 16 Text Body Compatible Line Spacing (`<a:bodyPr compatLnSpc="1"/>`)
    #[serde(default)]
    pub text_compat_ln_spc: bool,
    /// PowerPoint 16 Text Body Force Anti-Aliasing (`<a:bodyPr forceAA="1"/>`)
    #[serde(default)]
    pub text_force_aa: bool,
    /// PowerPoint 16 Text Body From WordArt (`<a:bodyPr fromWordArt="1"/>`)
    #[serde(default)]
    pub text_from_wordart: bool,
    /// PowerPoint 16 Picture Fixed Alpha / Opacity percent 1..=100 (`<a:blip><a:alphaModFix amt="..."/></a:blip>`; 0/100 = opaque)
    #[serde(default)]
    pub img_alpha_pct: f64,
    /// PowerPoint 16 Picture Color Replacement Source hex (`<a:blip><a:clrChange><a:clrFrom>...`)
    #[serde(default)]
    pub img_clr_repl_from: String,
    /// PowerPoint 16 Picture Color Replacement Target hex (`<a:blip><a:clrChange><a:clrTo>...`)
    #[serde(default)]
    pub img_clr_repl_to: String,
    /// PowerPoint 16 Preset Shadow (`<a:effectLst><a:prstShdw prst="shdw14" .../>`, e.g. "shdw1".."shdw20")
    #[serde(default)]
    pub preset_shadow: String,
    /// PowerPoint 16 Preset Shadow hex color (default "#000000")
    #[serde(default)]
    pub preset_shadow_color: String,
    /// PowerPoint 16 Animation Timing Repeat Count (`repeatCount="{n*1000}"`; 0/1 = once)
    #[serde(default)]
    pub animation_repeat_count: u32,
    /// PowerPoint 16 Animation Timing Auto-Reverse (`autoRev="1"`)
    #[serde(default)]
    pub animation_auto_reverse: bool,
    /// PowerPoint 16 Native Table Cell Merges (`gridSpan`, `rowSpan`, `hMerge`, `vMerge`)
    #[serde(default)]
    pub table_merges: Vec<PptTableMerge>,
    /// PowerPoint 16 Per-Cell Table Styles (custom fill, text color, bold, align)
    #[serde(default)]
    pub table_cell_styles: Vec<PptTableCellStyle>,
    /// PowerPoint 16 Built-in Table Style GUID (`<a:tblPr><a:tableStyleId>{5C22544A-...}</a:tableStyleId></a:tblPr>`)
    #[serde(default)]
    pub table_style_id: String,
    /// PowerPoint 16 Custom Freeform Vector Path commands (`<a:custGeom><a:pathLst><a:path>...`)
    #[serde(default)]
    pub custom_path: Vec<PptPathCmd>,
    /// PowerPoint 16 Text Run Hover Hyperlink URL (`<a:rPr><a:hlinkMouseOver r:id="..."/></a:rPr>`)
    #[serde(default)]
    pub text_hover_url: String,
    /// PowerPoint 16 Picture Bullet media filename (`<a:buBlip><a:blip r:embed="rId..."/></a:buBlip>`)
    #[serde(default)]
    pub bullet_image_name: String,
    /// PowerPoint 16 Shape Picture Fill media filename (`<p:spPr><a:blipFill><a:blip r:embed="..."/></a:blipFill></p:spPr>`)
    #[serde(default)]
    pub fill_image_name: String,
    /// PowerPoint 16 Shape Picture Fill tile mode (`<a:tile .../>` vs `<a:stretch><a:fillRect/></a:stretch>`)
    #[serde(default)]
    pub fill_image_tile: bool,
    /// PowerPoint 16 Motion Path SVG-like relative path (`<p:animMotion path="M 0 0 L 0.25 0.12 E"/>`)
    #[serde(default)]
    pub animation_motion_path: String,
    /// PowerPoint 16 Color Emphasis target RGB hex (`<p:animClr><p:to><a:srgbClr val="E53935"/></p:to></p:animClr>`)
    #[serde(default)]
    pub animation_color: String,
    /// PowerPoint 16 Grow/Shrink Emphasis scale percent (`<p:animScale><p:by x="150000" y="150000"/></p:animScale>`)
    #[serde(default)]
    pub animation_scale_pct: f64,
    /// PowerPoint 16 Spin Emphasis rotation angle in degrees (`<p:animRot by="21600000"/>`)
    #[serde(default)]
    pub animation_spin_deg: f64,
    /// PowerPoint 16 Glued Connector start shape element ID (`<p:cNvCxnSpPr><a:stCxn id="..." idx="..."/>`)
    #[serde(default)]
    pub start_conn_id: String,
    /// PowerPoint 16 Glued Connector start connection site index (0=top, 1=left, 2=bottom, 3=right)
    #[serde(default)]
    pub start_conn_idx: u32,
    /// PowerPoint 16 Glued Connector end shape element ID (`<p:cNvCxnSpPr><a:endCxn id="..." idx="..."/>`)
    #[serde(default)]
    pub end_conn_id: String,
    /// PowerPoint 16 Glued Connector end connection site index (0=top, 1=left, 2=bottom, 3=right)
    #[serde(default)]
    pub end_conn_idx: u32,
    /// PowerPoint 16 Embedded On-Slide Audio Media filename in deck.media (`<p:pic><p:nvPr><a:audioFile>` + `<p14:media>`)
    #[serde(default)]
    pub audio_name: String,
    /// PowerPoint 16 Embedded Audio playback volume percent 0..=100 (`<p:cMediaNode vol="80000"/>`; 0 = default 80%)
    #[serde(default)]
    pub audio_volume_pct: u32,
    /// PowerPoint 16 Embedded Audio auto-play on slide entry vs on-click trigger
    #[serde(default)]
    pub audio_auto_play: bool,
    /// Shape name, as in the selection pane
    #[serde(default)]
    pub name: String,
    /// Placeholder type, such as "title", "body", "obj" or "pic"
    #[serde(default)]
    pub placeholder: String,
    #[serde(default)]
    pub placeholder_idx: u32,
    #[serde(default)]
    pub table_col_widths_pt: Vec<f64>,
    /// The table style of PowerPoint gives the colours and borders; cells only have exceptions
    #[serde(default)]
    pub table_look_from_style: bool,
    /// The text body as read from the file, with a format for each paragraph and run. It is
    /// written back while the format in `source_text_key` still matches; new text is put into it.
    #[serde(default)]
    pub source_text: String,
    #[serde(default)]
    pub source_text_key: String,
    /// Shape ID in the file, which `PptSlide::source_timing` uses
    #[serde(default)]
    pub source_id: String,
    /// The groups that the element is in, the outermost first
    #[serde(default)]
    pub groups: Vec<PptGroup>,
    /// The geometry of a connector as read from the file (`<a:prstGeom>`)
    #[serde(default)]
    pub connector: String,
    /// `<p:spPr>` and `<p:style>` as read from the file. They hold what the shape does not take
    /// from the design, and are written back while `source_shape_key` matches.
    #[serde(default)]
    pub source_shape: String,
    #[serde(default)]
    pub source_shape_key: String,
    /// SmartArt, an embedded file, a video or other content of an element of kind `object`
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub object: Option<Box<PptObject>>,
    /// The table or chart as it is in the file
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub source_frame: Option<Box<PptFrame>>,
    /// The exact fill in the file, for the editor
    #[serde(default, skip_deserializing, skip_serializing_if = "Option::is_none")]
    pub paint: Option<Box<PptBackdrop>>,
    /// The colours, the picture and the pattern that `paint` stands for
    #[serde(default, skip_deserializing, skip_serializing_if = "Vec::is_empty")]
    pub paint_for: Vec<String>,
    /// While reading: the object that this picture stands for
    #[serde(skip)]
    pub object_index: Option<usize>,
}

/// Normalized vector path command for `<a:custGeom>` (`op`: "M", "L", "C", "Q", "A", "Z"; `pts`: normalized `[0..1, 0..1]` pairs; for "A", `[[wR_norm, hR_norm], [stAng_deg, swAng_deg]]`).
#[derive(Debug, Clone, Serialize, Deserialize, Default, PartialEq)]
pub struct PptPathCmd {
    #[serde(default)]
    pub op: String,
    #[serde(default)]
    pub pts: Vec<[f64; 2]>,
}

/// PowerPoint 16 Native Table Cell Merge block (`gridSpan` / `rowSpan` on anchor + `hMerge` / `vMerge` on covered cells).
#[derive(Debug, Clone, Serialize, Deserialize, Default, PartialEq, Eq)]
pub struct PptTableMerge {
    #[serde(default)]
    pub row: usize,
    #[serde(default)]
    pub col: usize,
    #[serde(default)]
    pub row_span: usize,
    #[serde(default)]
    pub col_span: usize,
}

/// PowerPoint 16 Per-Cell Table Style override (background fill, text color, bold, alignment, diagonal borders).
#[derive(Debug, Clone, Serialize, Deserialize, Default, PartialEq)]
pub struct PptTableCellStyle {
    #[serde(default)]
    pub row: usize,
    #[serde(default)]
    pub col: usize,
    #[serde(default)]
    pub fill_color: String,
    #[serde(default)]
    pub text_color: String,
    #[serde(default)]
    pub bold: Option<bool>,
    #[serde(default)]
    pub align: String,
    /// PowerPoint 16 Table Cell Diagonal Down border hex color (`<a:lnTlToBr>`)
    #[serde(default)]
    pub diag_down_color: String,
    /// PowerPoint 16 Table Cell Diagonal Up border hex color (`<a:lnBlToTr>`)
    #[serde(default)]
    pub diag_up_color: String,
    /// PowerPoint 16 Table Cell Diagonal border width in points (0.0 = default 1.5pt)
    #[serde(default)]
    pub diag_width_pt: f64,
    /// 0 = the default size
    #[serde(default)]
    pub font_size_pt: f64,
}

/// PowerPoint 16 Paragraph Tab Stop (`<a:tab pos="EMU" algn="l|ctr|r|dec"/>`).
#[derive(Debug, Clone, Serialize, Deserialize, Default, PartialEq)]
pub struct PptTabStop {
    #[serde(default)]
    pub pos_pt: f64,
    #[serde(default)]
    pub align: String,
}

fn default_font() -> String {
    "Calibri".to_string()
}
fn default_font_size() -> f64 {
    20.0
}
fn default_text_color() -> String {
    "#1F1F1F".to_string()
}
fn default_stroke_pt() -> f64 {
    1.2
}
fn default_fill_opacity() -> f64 {
    1.0
}
fn default_line_spacing() -> f64 {
    1.0
}
fn default_text_cols() -> u8 {
    1
}

pub(crate) fn hash_json(value: &impl Serialize) -> String {
    let mut hash = DefaultHasher::new();
    serde_json::to_string(value)
        .unwrap_or_default()
        .hash(&mut hash);
    format!("{:016x}", hash.finish())
}

/// The kind of element for a preset geometry.
fn kind_of_preset(prst: String) -> String {
    match prst.as_str() {
        "bentConnector2" | "bentConnector3" | "bentConnector4" | "bentConnector5" => {
            "connector_elbow".into()
        }
        "curvedConnector2" | "curvedConnector3" | "curvedConnector4" | "curvedConnector5" => {
            "connector_curved".into()
        }
        "straightConnector1" => "connector_straight".into(),
        _ => prst,
    }
}

impl PptElement {
    /// Identifies the look of the shape on a slide with this layout.
    fn shape_key(&self, layout: &str) -> String {
        let el = Self {
            paint: None,
            paint_for: Vec::new(),
            id: String::new(),
            text: String::new(),
            alt_text: String::new(),
            name: String::new(),
            hyperlink: String::new(),
            click_tooltip: String::new(),
            hidden: false,
            animation: String::new(),
            animation_repeat_count: 0,
            animation_auto_reverse: false,
            animation_motion_path: String::new(),
            animation_color: String::new(),
            animation_scale_pct: 0.0,
            animation_spin_deg: 0.0,
            source_text: String::new(),
            source_text_key: String::new(),
            source_id: String::new(),
            source_frame: None,
            start_conn_id: String::new(),
            end_conn_id: String::new(),
            source_shape: String::new(),
            source_shape_key: String::new(),
            ..self.clone()
        };
        hash_json(&(el, layout))
    }

    /// Identifies the format and the text, separated by a colon.
    fn text_key(&self) -> String {
        let el = Self {
            paint: None,
            paint_for: Vec::new(),
            id: String::new(),
            kind: String::new(),
            x_pt: 0.0,
            y_pt: 0.0,
            w_pt: 0.0,
            h_pt: 0.0,
            rotation_deg: 0.0,
            flip_h: false,
            flip_v: false,
            fill_color: String::new(),
            fill_opacity: 1.0,
            stroke_color: String::new(),
            stroke_pt: 0.0,
            stroke_dash: String::new(),
            shadow: false,
            animation: String::new(),
            animation_repeat_count: 0,
            animation_auto_reverse: false,
            animation_motion_path: String::new(),
            animation_color: String::new(),
            animation_scale_pct: 0.0,
            animation_spin_deg: 0.0,
            alt_text: String::new(),
            name: String::new(),
            hyperlink: String::new(),
            start_conn_id: String::new(),
            end_conn_id: String::new(),
            source_text: String::new(),
            source_text_key: String::new(),
            source_id: String::new(),
            groups: Vec::new(),
            connector: String::new(),
            source_shape: String::new(),
            source_shape_key: String::new(),
            text: String::new(),
            ..self.clone()
        };
        format!("{}:{}", hash_json(&el), hash_json(&self.text))
    }

    /// Remember that `source_text` is the text of the element as it is now.
    pub(crate) fn keep_text(&mut self) {
        if !self.source_text.is_empty() {
            self.source_text_key = self.text_key();
        }
    }

    /// Whether `source_text` still counts, and the new text to put into it if there is one.
    pub(crate) fn kept_text(&self) -> Option<Option<&str>> {
        if self.source_text.is_empty() {
            return None;
        }
        let key = self.text_key();
        let format_of = |k: &str| k.split(':').next().map(str::to_string);
        (format_of(&key) == format_of(&self.source_text_key))
            .then(|| (key != self.source_text_key).then_some(self.text.as_str()))
    }
}

impl Default for PptElement {
    fn default() -> Self {
        Self {
            id: "el1".into(),
            kind: "textbox".into(),
            x_pt: 72.0,
            y_pt: 72.0,
            w_pt: 400.0,
            h_pt: 80.0,
            text: String::new(),
            font_family: default_font(),
            font_size_pt: default_font_size(),
            bold: false,
            italic: false,
            underline: false,
            strike: false,
            all_caps: false,
            char_spacing_pt: 0.0,
            text_color: default_text_color(),
            align: "left".into(),
            vertical_align: String::new(),
            line_spacing: default_line_spacing(),
            space_before_pt: 0.0,
            space_after_pt: 0.0,
            list_kind: String::new(),
            fill_color: String::new(),
            fill_opacity: default_fill_opacity(),
            stroke_color: String::new(),
            stroke_pt: default_stroke_pt(),
            stroke_dash: String::new(),
            shadow: false,
            image_name: String::new(),
            table_rows: Vec::new(),
            animation: String::new(),
            rotation_deg: 0.0,
            flip_h: false,
            flip_v: false,
            hyperlink: String::new(),
            fill_gradient_end: String::new(),
            fill_gradient_angle_deg: default_grad_angle(),
            text_shadow: false,
            text_columns: default_text_cols(),
            end_arrow: false,
            start_arrow: false,
            corner_radius_pct: 0.0,
            margin_left_pt: 0.0,
            margin_right_pt: 0.0,
            margin_top_pt: 0.0,
            margin_bottom_pt: 0.0,
            chart: None,
            name: String::new(),
            placeholder: String::new(),
            placeholder_idx: 0,
            table_col_widths_pt: Vec::new(),
            table_look_from_style: false,
            source_text: String::new(),
            source_text_key: String::new(),
            source_id: String::new(),
            groups: Vec::new(),
            connector: String::new(),
            source_shape: String::new(),
            source_shape_key: String::new(),
            object: None,
            source_frame: None,
            object_index: None,
            paint: None,
            paint_for: Vec::new(),
            alt_text: String::new(),
            glow_color: String::new(),
            glow_radius_pt: 0.0,
            soft_edge_pt: 0.0,
            reflection: false,
            bevel_preset: String::new(),
            bevel_width_pt: 0.0,
            bevel_height_pt: 0.0,
            text_autofit: String::new(),
            text_vertical: String::new(),
            hover_action: String::new(),
            hover_tooltip: String::new(),
            text_warp: String::new(),
            lock_aspect_ratio: false,
            crop_left: 0.0,
            crop_top: 0.0,
            crop_right: 0.0,
            crop_bottom: 0.0,
            img_grayscale: false,
            img_bilevel_thresh: 0,
            img_brightness_pct: 0,
            img_contrast_pct: 0,
            stroke_compound: String::new(),
            stroke_cap: String::new(),
            bullet_color: String::new(),
            bullet_size_pct: 0,
            fill_pattern: String::new(),
            fill_pattern_fg: String::new(),
            fill_pattern_bg: String::new(),
            inner_shadow: false,
            stroke_join: String::new(),
            img_transparent_color: String::new(),
            rtl: false,
            text_highlight: String::new(),
            text_baseline_pct: 0,
            small_caps: false,
            double_strike: false,
            underline_style: String::new(),
            text_no_wrap: false,
            tab_stops: Vec::new(),
            hidden: false,
            text_outline_color: String::new(),
            text_outline_pt: 0.0,
            text_glow_color: String::new(),
            text_glow_radius_pt: 0.0,
            para_left_indent_pt: 0.0,
            para_first_line_indent_pt: 0.0,
            para_def_tab_sz_pt: 0.0,
            bullet_start_at: 0,
            bullet_char: String::new(),
            text_upright: false,
            start_arrow_type: String::new(),
            start_arrow_w: String::new(),
            start_arrow_len: String::new(),
            end_arrow_type: String::new(),
            end_arrow_w: String::new(),
            end_arrow_len: String::new(),
            text_opacity: default_fill_opacity(),
            bullet_font: String::new(),
            extrusion_pt: 0.0,
            contour_pt: 0.0,
            material_preset: String::new(),
            table_last_row: false,
            table_first_col: false,
            table_last_col: false,
            table_band_col: false,
            camera_preset: String::new(),
            camera_rot_lat_deg: 0.0,
            camera_rot_lon_deg: 0.0,
            camera_rot_rev_deg: 0.0,
            light_rig: String::new(),
            light_dir: String::new(),
            bevel_bottom_preset: String::new(),
            bevel_bottom_width_pt: 0.0,
            bevel_bottom_height_pt: 0.0,
            bullet_num_type: String::new(),
            para_right_indent_pt: 0.0,
            img_duotone_dark: String::new(),
            img_duotone_light: String::new(),
            img_blur_pt: 0.0,
            extrusion_color: String::new(),
            contour_color: String::new(),
            fill_gradient_type: String::new(),
            fill_gradient_mid_color: String::new(),
            fill_gradient_mid_pos: 0.0,
            para_indent_level: 0,
            click_action: String::new(),
            click_tooltip: String::new(),
            text_anchor_ctr: false,
            autofit_font_scale_pct: 0.0,
            autofit_ln_spc_reduction_pct: 0.0,
            kern_pt: 0.0,
            bullet_size_pt: 0.0,
            stroke_custom_dash: Vec::new(),
            text_body_rot_deg: 0.0,
            text_compat_ln_spc: false,
            text_force_aa: false,
            text_from_wordart: false,
            img_alpha_pct: 0.0,
            img_clr_repl_from: String::new(),
            img_clr_repl_to: String::new(),
            preset_shadow: String::new(),
            preset_shadow_color: String::new(),
            animation_repeat_count: 0,
            animation_auto_reverse: false,
            table_merges: Vec::new(),
            table_cell_styles: Vec::new(),
            table_style_id: String::new(),
            custom_path: Vec::new(),
            text_hover_url: String::new(),
            bullet_image_name: String::new(),
            fill_image_name: String::new(),
            fill_image_tile: false,
            animation_motion_path: String::new(),
            animation_color: String::new(),
            animation_scale_pct: 0.0,
            animation_spin_deg: 0.0,
            start_conn_id: String::new(),
            start_conn_idx: 0,
            end_conn_id: String::new(),
            end_conn_idx: 0,
            audio_name: String::new(),
            audio_volume_pct: 0,
            audio_auto_play: false,
        }
    }
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct PptComment {
    #[serde(default)]
    pub author: String,
    #[serde(default)]
    pub initials: String,
    #[serde(default)]
    pub text: String,
    #[serde(default)]
    pub x_pt: f64,
    #[serde(default)]
    pub y_pt: f64,
    #[serde(default)]
    pub date: String,
}

/// Colour, second colour, angle, pattern and picture of a background.
pub type PptFlatFill = (String, String, f64, String, String);

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct PptSlide {
    /// Media file behind the slide, on top of `bg_color`
    #[serde(default)]
    pub bg_image_name: String,
    /// `bg_key()` when the background came from the layout or the master, else empty
    #[serde(default)]
    pub source_bg_key: String,
    /// What the editor paints for a background that the values here do not describe completely
    #[serde(default, skip_deserializing)]
    pub backdrop: Option<PptBackdrop>,
    /// The values here that `backdrop` stands for
    #[serde(default, skip_deserializing)]
    pub backdrop_for: Option<PptFlatFill>,
    /// The look in `PptDeckModel::looks` for a slide with other colours than its layout
    #[serde(default, skip_deserializing)]
    pub source_look: String,
    /// The layout in `PptDeckModel::template` and the `layout_type` that it had
    #[serde(default)]
    pub source_layout: String,
    #[serde(default)]
    pub source_layout_type: String,
    /// The animation timing from the file, used while `source_timing_key` matches
    #[serde(default)]
    pub source_timing: String,
    #[serde(default)]
    pub source_timing_key: String,
    /// `<p:clrMapOvr>` of a slide that swaps the colours of the design, for example light and dark
    #[serde(default)]
    pub source_color_map: String,
    #[serde(default = "default_bg")]
    pub bg_color: String,
    /// Optional second gradient stop color (when non-empty, emits native PowerPoint 16 <a:gradFill>)
    #[serde(default)]
    pub bg_gradient_end: String,
    /// Linear gradient angle in degrees (0=horiz, 45=diag, 90=vertical, 135=rev-diag -> <a:lin ang="..."/>)
    #[serde(default = "default_grad_angle")]
    pub bg_gradient_angle_deg: f64,
    /// PowerPoint 16 Slide Background Pattern Fill preset (<a:pattFill prst="..."> e.g. "dnDiag", "ltDnDiag", "smGrid", "pct20", "pct90")
    #[serde(default)]
    pub bg_pattern: String,
    /// Pattern Fill foreground hex color (<a:fgClr><a:srgbClr val="..."/></a:fgClr>)
    #[serde(default)]
    pub bg_pattern_fg: String,
    /// Pattern Fill background hex color (<a:bgClr><a:srgbClr val="..."/></a:bgClr>)
    #[serde(default)]
    pub bg_pattern_bg: String,
    #[serde(default)]
    pub transition: String, // "", "fade", "push", "wipe", "split", "cut"
    /// Optional PowerPoint 16 transition direction for push/wipe: "", "l", "r", "u", "d"
    #[serde(default)]
    pub transition_dir: String,
    #[serde(default = "default_trans_ms")]
    pub transition_ms: u32,
    /// PowerPoint 16 exact transition duration in ms (`<mc:Choice Requires="p14"><p:transition p14:dur="1750">`; 0 = use legacy spd)
    #[serde(default)]
    pub transition_duration_ms: u32,
    /// Auto-advance slide after N milliseconds during slideshow (<p:transition advTm="..."/>)
    #[serde(default)]
    pub advance_after_ms: u32,
    /// Disable advance on mouse click (<p:transition advClick="0"/> for unattended Kiosk decks)
    #[serde(default)]
    pub disable_advance_on_click: bool,
    /// PowerPoint 16 Embedded Slide Transition Sound WAV filename in deck.media (`<p:sndAc><p:stSnd><p:snd r:embed="rId..." name="..."/></p:stSnd></p:sndAc>`)
    #[serde(default)]
    pub transition_sound_name: String,
    #[serde(default)]
    pub notes: String,
    #[serde(default)]
    pub show_slide_number: bool,
    #[serde(default)]
    pub footer_text: String,
    /// Optional Slide Date/Time placeholder text (<p:ph type="dt" .../>)
    #[serde(default)]
    pub date_text: String,
    /// Optional PowerPoint 16 Slide Section name (<p14:sectionLst> in presentation.xml)
    #[serde(default)]
    pub section_title: String,
    #[serde(default)]
    pub hidden: bool,
    /// PowerPoint 16 Hide Background Graphics / Master Shapes (`<p:sld showMasterSp="0">`)
    #[serde(default)]
    pub hide_master_shapes: bool,
    /// PowerPoint 16 slide layout key: "", "title", "content", "section", "two_col", "comparison", "title_only", "blank", "content_caption", "picture_caption", "vert_text", "vert_title"
    #[serde(default)]
    pub layout_type: String,
    #[serde(default)]
    pub elements: Vec<PptElement>,
    /// PowerPoint 16 slide review comments (persisted via ppt/comments/commentN.xml + ppt/commentAuthors.xml)
    #[serde(default)]
    pub comments: Vec<PptComment>,
    /// PowerPoint 16 Slide Custom Metadata Tags (`ppt/tags/tagN.xml`: `<p:tagLst><p:tag name="..." val="..."/></p:tagLst>`)
    #[serde(default)]
    pub tags: Vec<(String, String)>,
}

fn default_bg() -> String {
    "#FFFFFF".to_string()
}
fn default_trans_ms() -> u32 {
    500
}
fn default_grad_angle() -> f64 {
    90.0
}

impl PptSlide {
    /// Identifies the background.
    /// The background as the editor knows it.
    fn flat_fill(&self) -> PptFlatFill {
        (
            self.bg_color.to_ascii_lowercase(),
            self.bg_gradient_end.clone(),
            self.bg_gradient_angle_deg,
            self.bg_pattern.clone(),
            self.bg_image_name.clone(),
        )
    }

    fn bg_key(&self) -> String {
        let angle = self.bg_gradient_angle_deg.to_string();
        hash_json(&[
            self.bg_color.to_ascii_lowercase().as_str(),
            &self.bg_gradient_end,
            &angle,
            &self.bg_pattern,
            &self.bg_pattern_fg,
            &self.bg_pattern_bg,
            &self.bg_image_name,
        ])
    }

    /// Identifies what the user can change about the animations.
    fn timing_key(&self) -> String {
        let by_text = ppt_keep::timing_uses_text(&self.source_timing);
        let list: Vec<_> = self
            .elements
            .iter()
            .filter(|el| by_text || !el.animation.is_empty())
            .map(|el| {
                let numbers = [el.animation_scale_pct, el.animation_spin_deg];
                (
                    (&el.source_id, &el.animation, el.animation_repeat_count),
                    (el.animation_auto_reverse, &el.animation_motion_path),
                    (&el.animation_color, numbers),
                    if by_text { el.text.as_str() } else { "" },
                )
            })
            .collect();
        hash_json(&list)
    }
}

impl Default for PptSlide {
    fn default() -> Self {
        Self {
            bg_image_name: String::new(),
            source_bg_key: String::new(),
            backdrop: None,
            backdrop_for: None,
            source_look: String::new(),
            source_layout: String::new(),
            source_layout_type: String::new(),
            source_timing: String::new(),
            source_timing_key: String::new(),
            source_color_map: String::new(),
            bg_color: default_bg(),
            bg_gradient_end: String::new(),
            bg_gradient_angle_deg: default_grad_angle(),
            bg_pattern: String::new(),
            bg_pattern_fg: String::new(),
            bg_pattern_bg: String::new(),
            transition: String::new(),
            transition_dir: String::new(),
            transition_ms: default_trans_ms(),
            transition_duration_ms: 0,
            advance_after_ms: 0,
            disable_advance_on_click: false,
            transition_sound_name: String::new(),
            notes: String::new(),
            show_slide_number: false,
            footer_text: String::new(),
            date_text: String::new(),
            section_title: String::new(),
            hidden: false,
            hide_master_shapes: false,
            layout_type: String::new(),
            elements: Vec::new(),
            comments: Vec::new(),
            tags: Vec::new(),
        }
    }
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct PptCustomShow {
    #[serde(default)]
    pub name: String,
    /// 0-based slide indices included in this named custom show
    #[serde(default)]
    pub slide_indices: Vec<usize>,
}

/// PowerPoint 16 Colored Slide Drawing Guide (`ppt/presentation.xml` `<p15:sldGuideLst><p15:guide ...>`).
#[derive(Debug, Clone, Serialize, Deserialize, Default, PartialEq)]
pub struct PptSlideGuide {
    /// "horz" (horizontal) or "vert" (vertical)
    #[serde(default)]
    pub orient: String,
    /// Position in points (OOXML stores 1/8 pt: `pos = round(pos_pt * 8.0)`)
    #[serde(default)]
    pub pos_pt: f64,
    /// RGB hex color (e.g. "#699605" -> `<p15:clr><a:srgbClr val="699605"/></p15:clr>`)
    #[serde(default)]
    pub color: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct PptDeckModel {
    #[serde(default = "default_w")]
    pub slide_width_pt: f64,
    #[serde(default = "default_h")]
    pub slide_height_pt: f64,
    #[serde(default)]
    pub slides: Vec<PptSlide>,
    #[serde(default)]
    pub media: HashMap<String, String>,
    /// The masters, layouts and themes of the file; empty for the design of this app
    #[serde(default)]
    pub template: Vec<PptTemplatePart>,
    /// What the editor paints below the slides, by the path of the layout in `template`
    #[serde(default, skip_deserializing)]
    pub looks: HashMap<String, PptLook>,
    #[serde(default)]
    pub doc_title: String,
    #[serde(default)]
    pub doc_author: String,
    #[serde(default)]
    pub doc_subject: String,
    /// Document category (docProps/core.xml <cp:category>)
    #[serde(default)]
    pub doc_category: String,
    /// Continuous loop until Esc in PowerPoint Slide Show (<p:showPr loop="1"/> in ppt/presProps.xml)
    #[serde(default)]
    pub slideshow_loop: bool,
    /// Optional base64-encoded JPEG preview embedded as docProps/thumbnail.jpeg (PowerPoint 16 parity)
    #[serde(default)]
    pub thumbnail_b64: String,
    /// Optional custom theme accent1 hex color (e.g. "#185ABD") emitted into ppt/theme/theme1.xml
    #[serde(default)]
    pub theme_accent: String,
    /// PowerPoint 16 starting slide number (<p:presentation firstSlideNum="N"/>; 0/1 = default 1)
    #[serde(default)]
    pub first_slide_num: u32,
    /// PowerPoint 16 Show Without Animation (<p:showPr showAnimation="0"/> in ppt/presProps.xml)
    #[serde(default)]
    pub show_without_animation: bool,
    /// PowerPoint 16 Slide Show Type: "" / "speaker" (<p:present/>), "browse" (<p:browse/>), or "kiosk" (<p:kiosk/>)
    #[serde(default)]
    pub slideshow_type: String,
    /// PowerPoint 16 Kiosk restart interval in ms (<p:kiosk restart="..."/>)
    #[serde(default)]
    pub slideshow_kiosk_restart_ms: u32,
    /// PowerPoint 16 Manual slide advance (<p:showPr useTimings="0"/>)
    #[serde(default)]
    pub slideshow_manual_advance: bool,
    /// PowerPoint 16 Show without narration (<p:showPr showNarration="0"/>)
    #[serde(default)]
    pub slideshow_no_narration: bool,
    /// PowerPoint 16 Slide show range 1-based inclusive (<p:sldRg st="..." end="..."/>)
    #[serde(default)]
    pub slideshow_range_start: u32,
    #[serde(default)]
    pub slideshow_range_end: u32,
    /// PowerPoint 16 Slide show pen color hex (<p:penClr><a:srgbClr val="..."/></p:penClr>)
    #[serde(default)]
    pub slideshow_pen_color: String,
    /// PowerPoint 16 Named Custom Slide Shows (<p:custShowLst> in ppt/presentation.xml)
    #[serde(default)]
    pub custom_shows: Vec<PptCustomShow>,
    /// PowerPoint 16 Handout Master header text (`ppt/handoutMasters/handoutMaster1.xml`)
    #[serde(default)]
    pub handout_header: String,
    /// PowerPoint 16 Handout Master footer text (`ppt/handoutMasters/handoutMaster1.xml`)
    #[serde(default)]
    pub handout_footer: String,
    /// PowerPoint 16 Handout Master date text (`ppt/handoutMasters/handoutMaster1.xml`)
    #[serde(default)]
    pub handout_date: String,
    /// PowerPoint 16 Custom Document Properties (`docProps/custom.xml`)
    #[serde(default)]
    pub custom_props: HashMap<String, String>,
    /// PowerPoint 16 View Properties last active view (`ppt/viewProps.xml` `<p:viewPr lastView="...">`: "", "sldView", "sldSorterView", "notesView", "outlineView", "sldMasterView", "handoutView")
    #[serde(default)]
    pub view_last_view: String,
    /// PowerPoint 16 Slide View zoom percentage 10..=400 (`ppt/viewProps.xml` `<p:slideViewPr>...<a:sx n="..." d="100"/>`; 0 = default)
    #[serde(default)]
    pub view_zoom_pct: u32,
    /// PowerPoint 16 Grid spacing in points (`ppt/viewProps.xml` `<p:gridSpacing cx="..." cy="..."/>`; 0 = default 6.0pt / 76200 EMU)
    #[serde(default)]
    pub grid_spacing_pt: f64,
    /// PowerPoint 16 Show Comments in View Properties (`ppt/viewProps.xml` `<p:viewPr showComments="0|1">`; None = default true)
    #[serde(default)]
    pub view_show_comments: Option<bool>,
    /// PowerPoint 16 Embed only characters used in the presentation (`<p:presentation saveSubsetFonts="1">`)
    #[serde(default)]
    pub save_subset_fonts: bool,
    /// PowerPoint 16 Embed TrueType fonts in the file (`<p:presentation embedTrueTypeFonts="1">`)
    #[serde(default)]
    pub embed_truetype_fonts: bool,
    /// PowerPoint 16 Auto-compress pictures on save (`<p:presentation autoCompressPictures="0|1">`; None = default)
    #[serde(default)]
    pub auto_compress_pictures: Option<bool>,
    /// PowerPoint 16 Right-to-Left presentation layout direction (`<p:presentation rtl="1">`)
    #[serde(default)]
    pub rtl: bool,
    /// PowerPoint 16 Hide special placeholders (header/footer/date/slideNum) on title slide (`<p:presentation showSpecialPlsOnTitleSld="0">`)
    #[serde(default)]
    pub hide_special_placeholders_on_title: bool,
    /// PowerPoint 16 Remove Personal Information on Save (`<p:presentation removePersonalInfoOnSave="1">`)
    #[serde(default)]
    pub remove_personal_info_on_save: bool,
    /// Extended properties (`docProps/app.xml`: `<PresentationFormat>`, `<Manager>`, `<Company>`, `<HyperlinkBase>`)
    #[serde(default)]
    pub presentation_format: String,
    #[serde(default)]
    pub doc_manager: String,
    #[serde(default)]
    pub doc_company: String,
    #[serde(default)]
    pub doc_hyperlink_base: String,
    /// Extended Core properties (`docProps/core.xml`: keywords, description, contentStatus, lastModifiedBy, revision, created, modified)
    #[serde(default)]
    pub doc_keywords: String,
    #[serde(default)]
    pub doc_description: String,
    #[serde(default)]
    pub doc_status: String,
    #[serde(default)]
    pub doc_last_modified_by: String,
    #[serde(default)]
    pub doc_revision: String,
    #[serde(default)]
    pub doc_created_utc: String,
    #[serde(default)]
    pub doc_modified_utc: String,
    /// PowerPoint 16 Notes Master Header / Footer / Date (`ppt/notesMasters/notesMaster1.xml`)
    #[serde(default)]
    pub notes_header: String,
    #[serde(default)]
    pub notes_footer: String,
    #[serde(default)]
    pub notes_date: String,
    /// PowerPoint 16 Presentation Custom Metadata Tags (`ppt/tags/tag1.xml`: `<p:tagLst><p:tag name="..." val="..."/></p:tagLst>`)
    #[serde(default)]
    pub tags: Vec<(String, String)>,
    /// PowerPoint 16 Photo Album metadata (`<p:photoAlbum bw="1" showCaptions="1" layout="..." frame="..."/>`)
    #[serde(default)]
    pub photo_album_bw: bool,
    #[serde(default)]
    pub photo_album_show_captions: bool,
    #[serde(default)]
    pub photo_album_layout: String,
    #[serde(default)]
    pub photo_album_frame: String,
    /// PowerPoint 16 Modify Password Verifier (`<p:modifyVerifier .../>` in ppt/presentation.xml)
    #[serde(default)]
    pub modify_verifier_algorithm: String,
    #[serde(default)]
    pub modify_verifier_salt_b64: String,
    #[serde(default)]
    pub modify_verifier_hash_b64: String,
    #[serde(default)]
    pub modify_verifier_spin_count: u32,
    /// PowerPoint 16 Colored Slide Drawing Guides (`ppt/presentation.xml` `<p15:sldGuideLst>`)
    #[serde(default)]
    pub guides: Vec<PptSlideGuide>,
}

fn default_w() -> f64 {
    960.0 // 13.333 in * 72 (16:9 widescreen)
}
fn default_h() -> f64 {
    540.0 // 7.5 in * 72
}

impl Default for PptDeckModel {
    fn default() -> Self {
        Self {
            slide_width_pt: default_w(),
            slide_height_pt: default_h(),
            slides: vec![PptSlide::default()],
            media: HashMap::new(),
            template: Vec::new(),
            looks: HashMap::new(),
            doc_title: String::new(),
            doc_author: String::new(),
            doc_subject: String::new(),
            doc_category: String::new(),
            slideshow_loop: false,
            thumbnail_b64: String::new(),
            theme_accent: String::new(),
            first_slide_num: 0,
            show_without_animation: false,
            slideshow_type: String::new(),
            slideshow_kiosk_restart_ms: 0,
            slideshow_manual_advance: false,
            slideshow_no_narration: false,
            slideshow_range_start: 0,
            slideshow_range_end: 0,
            slideshow_pen_color: String::new(),
            custom_shows: Vec::new(),
            handout_header: String::new(),
            handout_footer: String::new(),
            handout_date: String::new(),
            custom_props: HashMap::new(),
            view_last_view: String::new(),
            view_zoom_pct: 0,
            grid_spacing_pt: 0.0,
            view_show_comments: None,
            save_subset_fonts: false,
            embed_truetype_fonts: false,
            auto_compress_pictures: None,
            rtl: false,
            hide_special_placeholders_on_title: false,
            remove_personal_info_on_save: false,
            presentation_format: String::new(),
            doc_manager: String::new(),
            doc_company: String::new(),
            doc_hyperlink_base: String::new(),
            doc_keywords: String::new(),
            doc_description: String::new(),
            doc_status: String::new(),
            doc_last_modified_by: String::new(),
            doc_revision: String::new(),
            doc_created_utc: String::new(),
            doc_modified_utc: String::new(),
            notes_header: String::new(),
            notes_footer: String::new(),
            notes_date: String::new(),
            tags: Vec::new(),
            photo_album_bw: false,
            photo_album_show_captions: false,
            photo_album_layout: String::new(),
            photo_album_frame: String::new(),
            modify_verifier_algorithm: String::new(),
            modify_verifier_salt_b64: String::new(),
            modify_verifier_hash_b64: String::new(),
            modify_verifier_spin_count: 0,
            guides: Vec::new(),
        }
    }
}

fn build_tags_xml(tags: &[(String, String)]) -> String {
    let mut out = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:tagLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">"#,
    );
    for (k, v) in tags {
        if !k.trim().is_empty() {
            out.push_str(&format!(
                r#"<p:tag name="{}" val="{}"/>"#,
                xml_escape(k.trim()),
                xml_escape(v)
            ));
        }
    }
    out.push_str("</p:tagLst>");
    out
}

fn parse_tags_xml(xml: &str) -> Vec<(String, String)> {
    let mut tags = Vec::new();
    let mut r = Reader::from_str(xml);
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                if e.name().as_ref() == "p:tag" {
                    if let (Some(nm), Some(val)) = (parse_attr(e, "name"), parse_attr(e, "val")) {
                        if !nm.trim().is_empty() {
                            tags.push((nm, val));
                        }
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    tags
}

fn parse_internal_slide_jump_num(raw: &str) -> Option<u32> {
    let s = raw.trim();
    let lower = s.to_ascii_lowercase();
    if let Some(rest) = lower.strip_prefix("slide:") {
        return rest.trim().parse::<u32>().ok().filter(|&n| n >= 1);
    }
    let fname = Path::new(s)
        .file_name()
        .and_then(|n| n.to_str())
        .unwrap_or(s);
    let fl = fname.to_ascii_lowercase();
    if let Some(mid) = fl
        .strip_prefix("slide")
        .and_then(|r| r.strip_suffix(".xml"))
    {
        return mid.parse::<u32>().ok().filter(|&n| n >= 1);
    }
    None
}

fn normalize_parsed_slide_hyperlink(target: &str) -> String {
    if let Some(n) = parse_internal_slide_jump_num(target) {
        format!("slide:{n}")
    } else {
        target.to_string()
    }
}

#[derive(Default)]
struct PptCoreProps {
    title: String,
    author: String,
    subject: String,
    category: String,
    keywords: String,
    description: String,
    status: String,
    last_modified_by: String,
    revision: String,
    created_utc: String,
    modified_utc: String,
}

fn parse_ppt_core_props(xml: &str) -> PptCoreProps {
    let mut r = Reader::from_str(xml);
    let mut out = PptCoreProps::default();
    let mut cur = "";
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                cur = if tag.ends_with("title") {
                    "title"
                } else if tag.ends_with("creator") {
                    "creator"
                } else if tag.ends_with("subject") {
                    "subject"
                } else if tag.ends_with("category") {
                    "category"
                } else if tag.ends_with("keywords") {
                    "keywords"
                } else if tag.ends_with("description") {
                    "description"
                } else if tag.ends_with("contentStatus") {
                    "contentStatus"
                } else if tag.ends_with("lastModifiedBy") {
                    "lastModifiedBy"
                } else if tag.ends_with("revision") {
                    "revision"
                } else if tag.ends_with("created") {
                    "created"
                } else if tag.ends_with("modified") {
                    "modified"
                } else {
                    ""
                };
            }
            Ok(Event::End(_)) => cur = "",
            Ok(Event::Text(ref t)) => match cur {
                "title" => out.title.push_str(t.as_ref()),
                "creator" => out.author.push_str(t.as_ref()),
                "subject" => out.subject.push_str(t.as_ref()),
                "category" => out.category.push_str(t.as_ref()),
                "keywords" => out.keywords.push_str(t.as_ref()),
                "description" => out.description.push_str(t.as_ref()),
                "contentStatus" => out.status.push_str(t.as_ref()),
                "lastModifiedBy" => out.last_modified_by.push_str(t.as_ref()),
                "revision" => out.revision.push_str(t.as_ref()),
                "created" => out.created_utc.push_str(t.as_ref()),
                "modified" => out.modified_utc.push_str(t.as_ref()),
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

fn parse_attr_exact_or_suffix(
    e: &quick_xml::events::BytesStart<'_>,
    exact: &str,
) -> Option<String> {
    for attr in e.attributes().flatten() {
        let key: &str = attr.key.as_ref();
        if key == exact {
            return Some(attr.value.to_string());
        }
    }
    None
}

#[derive(Default)]
struct PresPropsParsed {
    is_loop: bool,
    no_anim: bool,
    show_type: String,
    kiosk_restart_ms: u32,
    manual_advance: bool,
    no_narration: bool,
    range_start: u32,
    range_end: u32,
    pen_color: String,
}

fn parse_pres_props_flags(xml: &str) -> PresPropsParsed {
    let mut r = Reader::from_str(xml);
    let mut out = PresPropsParsed::default();
    let mut in_pen_clr = false;
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                let qn = e.name();
                match qn.as_ref() {
                    "p:showPr" => {
                        if let Some(lp) = parse_attr(e, "loop") {
                            out.is_loop = lp == "1" || lp.eq_ignore_ascii_case("true");
                        }
                        if let Some(sa) = parse_attr(e, "showAnimation") {
                            out.no_anim = sa == "0" || sa.eq_ignore_ascii_case("false");
                        }
                        if let Some(ut) = parse_attr(e, "useTimings") {
                            out.manual_advance = ut == "0" || ut.eq_ignore_ascii_case("false");
                        }
                        if let Some(sn) = parse_attr(e, "showNarration") {
                            out.no_narration = sn == "0" || sn.eq_ignore_ascii_case("false");
                        }
                    }
                    "p:kiosk" => {
                        out.show_type = "kiosk".to_string();
                        if let Some(v) =
                            parse_attr(e, "restart").and_then(|s| s.parse::<u32>().ok())
                        {
                            out.kiosk_restart_ms = v;
                        }
                    }
                    "p:browse" => out.show_type = "browse".to_string(),
                    "p:present" => {
                        if out.show_type.is_empty() {
                            out.show_type = "speaker".to_string();
                        }
                    }
                    "p:sldRg" => {
                        if let Some(st) = parse_attr(e, "st").and_then(|s| s.parse::<u32>().ok()) {
                            out.range_start = st;
                        }
                        if let Some(en) = parse_attr(e, "end").and_then(|s| s.parse::<u32>().ok()) {
                            out.range_end = en;
                        }
                    }
                    "p:penClr" => in_pen_clr = true,
                    "a:srgbClr" if in_pen_clr => {
                        if let Some(v) = parse_attr(e, "val") {
                            let clean = v.trim().trim_start_matches('#');
                            if clean.len() == 6 {
                                out.pen_color = format!("#{}", clean.to_ascii_uppercase());
                            }
                        }
                    }
                    "a:prstClr" if in_pen_clr => {
                        if let Some(v) = parse_attr(e, "val") {
                            out.pen_color = match v.to_ascii_lowercase().as_str() {
                                "red" => "#FF0000".to_string(),
                                "blue" => "#0000FF".to_string(),
                                "green" => "#008000".to_string(),
                                "black" => "#000000".to_string(),
                                _ => v,
                            };
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::End(ref e)) => {
                if e.name().as_ref() == "p:penClr" {
                    in_pen_clr = false;
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

fn xml_escape(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for ch in clean(s).chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            _ => out.push(ch),
        }
    }
    out
}

/// A line width from the file, or `default` if there is none.
fn width_or(pt: f64, default: f64) -> f64 {
    if pt > 0.0 {
        pt
    } else {
        default
    }
}

fn read_zip_text(archive: &mut ZipArchive<Cursor<&[u8]>>, name: &str) -> Option<String> {
    let mut f = archive.by_name(name).ok()?;
    let mut s = String::new();
    f.read_to_string(&mut s).ok()?;
    Some(s)
}

fn parse_rels(xml: &str) -> HashMap<String, String> {
    let mut out = HashMap::new();
    let mut r = Reader::from_str(xml);
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                if e.name().as_ref().ends_with("Relationship") {
                    if let (Some(id), Some(target)) = (parse_attr(e, "Id"), parse_attr(e, "Target"))
                    {
                        out.insert(id, target);
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

/// Load the layout at `layout_path` with its master and theme.
fn load_parents(archive: &mut ZipArchive<Cursor<&[u8]>>, layout_path: &str) -> Option<Deck> {
    let mut rels = |path: &str| {
        let (dir, file) = path.rsplit_once('/')?;
        read_zip_text(archive, &format!("{dir}/_rels/{file}.rels")).map(|x| parse_rels(&x))
    };
    let related = |path: &str, rels: &HashMap<String, String>, kind: &str| {
        let target = rels.values().find(|t| t.contains(kind))?;
        Some(ppt_keep::resolve(path, target))
    };
    let layout_rels = rels(layout_path)?;
    let master_path = related(layout_path, &layout_rels, "slideMasters/")?;
    let master_rels = rels(&master_path)?;
    let theme_path = related(&master_path, &master_rels, "theme/")?;
    let theme_rels = rels(&theme_path).unwrap_or_default();
    let deck = Deck::load(
        read_zip_text(archive, layout_path).as_deref(),
        &read_zip_text(archive, &master_path)?,
        &read_zip_text(archive, &theme_path)?,
        read_zip_text(archive, "ppt/presentation.xml").as_deref(),
    )?;
    let mut deck = deck.with_rels(&layout_rels, &master_rels, &theme_rels);
    deck.master_path = master_path;
    Some(deck)
}

fn parse_notes_text(xml: &str) -> String {
    // A notes page also holds the header, footer, date and slide number
    if let Some(page) = Node::parse(xml) {
        let ph = |n: &Node| n.at(&["p:nvSpPr", "p:nvPr", "p:ph"]).cloned();
        let shapes = page.at(&["p:cSld", "p:spTree"]);
        let body = shapes.and_then(|t| {
            t.nodes()
                .find(|n| ph(n).is_some_and(|p| p.attr("type") == Some("body")))
        });
        if let Some(body) = body {
            return shape_text(&body.to_xml());
        }
    }
    shape_text(xml)
}

fn shape_text(xml: &str) -> String {
    let mut r = Reader::from_str(xml);
    let mut parts = Vec::new();
    let mut cur = String::new();
    let mut in_t = false;
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) => {
                if e.name().as_ref() == "a:t" {
                    in_t = true;
                }
            }
            Ok(Event::End(ref e)) => {
                if e.name().as_ref() == "a:t" {
                    in_t = false;
                } else if e.name().as_ref() == "a:p" {
                    if !cur.trim().is_empty() {
                        parts.push(cur.clone());
                    }
                    cur.clear();
                }
            }
            Ok(Event::Text(ref t)) => {
                if in_t {
                    cur.push_str(t.as_ref());
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    parts.join("\n")
}

fn parse_hms_anim_from_descr(descr: &str) -> String {
    for part in descr.split([';', ',', ' ']) {
        if let Some(val) = part.trim().strip_prefix("hms:anim=") {
            return val.trim().to_string();
        }
    }
    String::new()
}

fn preset_id_to_anim(preset_id: &str) -> &'static str {
    match preset_id {
        "10" => "fade",
        "2" => "fly",
        "23" | "53" | "58" => "zoom",
        _ => "fade",
    }
}

struct TimingEntry<'a> {
    sp_id: usize,
    anim: &'a str,
    repeat_cnt: u32,
    auto_rev: bool,
    motion_path: &'a str,
    anim_color: &'a str,
    scale_pct: f64,
    spin_deg: f64,
}

#[derive(Default, Clone)]
struct ParsedTimingAnim {
    anim: String,
    repeat: u32,
    autorev: bool,
    motion_path: String,
    color: String,
    scale_pct: f64,
    spin_deg: f64,
}

fn build_timing_xml(animated: &[TimingEntry<'_>], audio_media: &[(usize, u32, bool)]) -> String {
    if animated.is_empty() && audio_media.is_empty() {
        return String::new();
    }
    let mut seq_children = String::new();
    let mut bld_list = String::new();
    let mut extra_root_children = String::new();
    let mut next_id: u32 = 3;

    for entry in animated {
        let sp_id = entry.sp_id;
        let anim = entry.anim;
        let repeat_cnt = entry.repeat_cnt;
        let auto_rev = entry.auto_rev;
        let p_outer = next_id;
        let p_mid = next_id + 1;
        let p_eff = next_id + 2;
        next_id += 3;

        let is_entr = matches!(anim, "fade" | "fly" | "zoom");
        let vis_xml = if is_entr {
            let c_vis = next_id;
            next_id += 1;
            format!(
                r#"<p:set><p:cBhvr><p:cTn id="{c_vis}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>"#
            )
        } else {
            String::new()
        };

        let (preset_class, preset_id, preset_sub, effect_body) = match anim {
            "fly" => {
                let c_x = next_id;
                let c_y = next_id + 1;
                next_id += 2;
                (
                    "entr",
                    2,
                    4,
                    format!(
                        r##"<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{c_x}" dur="500" fill="hold"/><p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_x</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav></p:tavLst></p:anim><p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{c_y}" dur="500" fill="hold"/><p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="1+#ppt_h/2"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav></p:tavLst></p:anim>"##
                    ),
                )
            }
            "zoom" => {
                let c_w = next_id;
                let c_h = next_id + 1;
                next_id += 2;
                (
                    "entr",
                    23,
                    16,
                    format!(
                        r##"<p:anim calcmode="lin" valueType="num"><p:cBhvr><p:cTn id="{c_w}" dur="500" fill="hold"/><p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_w</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:fltVal val="0"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_w"/></p:val></p:tav></p:tavLst></p:anim><p:anim calcmode="lin" valueType="num"><p:cBhvr><p:cTn id="{c_h}" dur="500" fill="hold"/><p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_h</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:fltVal val="0"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_h"/></p:val></p:tav></p:tavLst></p:anim>"##
                    ),
                )
            }
            "motion" => {
                let c_m = next_id;
                next_id += 1;
                let mpath = if entry.motion_path.trim().is_empty() {
                    "M 0 0 L 0.25 0.12 E"
                } else {
                    entry.motion_path.trim()
                };
                (
                    "path",
                    0,
                    0,
                    format!(
                        r#"<p:animMotion origin="layout" path="{}" pathEditMode="relative" ptsTypes=""><p:cBhvr><p:cTn id="{c_m}" dur="2000" fill="hold"/><p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion>"#,
                        xml_escape(mpath)
                    ),
                )
            }
            "spin" => {
                let c_r = next_id;
                next_id += 1;
                let deg = if entry.spin_deg.abs() > 0.1 {
                    entry.spin_deg
                } else {
                    360.0
                };
                let by_units = (deg * 60000.0).round() as i64;
                (
                    "emph",
                    8,
                    0,
                    format!(
                        r#"<p:animRot by="{by_units}"><p:cBhvr><p:cTn id="{c_r}" dur="2000" fill="hold"/><p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl><p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>"#
                    ),
                )
            }
            "grow_shrink" => {
                let c_s = next_id;
                next_id += 1;
                let pct = if entry.scale_pct > 1.0 && entry.scale_pct.is_finite() {
                    entry.scale_pct.clamp(10.0, 500.0)
                } else {
                    150.0
                };
                let s_units = (pct * 1000.0).round() as i64;
                (
                    "emph",
                    6,
                    0,
                    format!(
                        r#"<p:animScale><p:cBhvr><p:cTn id="{c_s}" dur="2000" fill="hold"/><p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl></p:cBhvr><p:by x="{s_units}" y="{s_units}"/></p:animScale>"#
                    ),
                )
            }
            "fill_color" => {
                let c_c = next_id;
                next_id += 1;
                let raw = entry.anim_color.trim().trim_start_matches('#');
                let chex = if raw.len() == 6 && raw.chars().all(|c| c.is_ascii_hexdigit()) {
                    raw.to_ascii_uppercase()
                } else {
                    "E53935".to_string()
                };
                (
                    "emph",
                    7,
                    0,
                    format!(
                        r#"<p:animClr clrSpc="rgb" dir="cw"><p:cBhvr override="childStyle"><p:cTn id="{c_c}" dur="2000" fill="hold"/><p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl><p:attrNameLst><p:attrName>style.color</p:attrName></p:attrNameLst></p:cBhvr><p:to><a:srgbClr val="{chex}"/></p:to></p:animClr>"#
                    ),
                )
            }
            _ => {
                let c_fade = next_id;
                next_id += 1;
                (
                    "entr",
                    10,
                    0,
                    format!(
                        r#"<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{c_fade}" dur="500"/><p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl></p:cBhvr></p:animEffect>"#
                    ),
                )
            }
        };

        let rep_attr = if repeat_cnt >= 2 {
            format!(r#" repeatCount="{}""#, repeat_cnt.min(100) * 1000)
        } else {
            String::new()
        };
        let rev_attr = if auto_rev { r#" autoRev="1""# } else { "" };
        seq_children.push_str(&format!(
            r#"<p:par><p:cTn id="{p_outer}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="{p_mid}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="{p_eff}" presetID="{preset_id}" presetClass="{preset_class}" presetSubtype="{preset_sub}"{rep_attr}{rev_attr} fill="hold" grpId="0" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>{vis_xml}{effect_body}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>"#
        ));
        bld_list.push_str(&format!(r#"<p:bldP spid="{sp_id}" grpId="0" animBg="1"/>"#));
    }

    for &(sp_id, vol_pct, auto_play) in audio_media {
        let vol_units = if vol_pct > 0 {
            vol_pct.min(100) * 1000
        } else {
            80000
        };
        if auto_play {
            let id1 = next_id;
            let id2 = next_id + 1;
            let id3 = next_id + 2;
            let id4 = next_id + 3;
            next_id += 4;
            seq_children.push_str(&format!(
                r#"<p:par><p:cTn id="{id1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="{id2}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="{id3}" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="withEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="{id4}" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>"#
            ));
        } else {
            let id1 = next_id;
            let id2 = next_id + 1;
            let id3 = next_id + 2;
            let id4 = next_id + 3;
            let id5 = next_id + 4;
            next_id += 5;
            extra_root_children.push_str(&format!(
                r#"<p:seq concurrent="1" nextAc="seek"><p:cTn id="{id1}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl></p:cond></p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst><p:par><p:cTn id="{id2}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="{id3}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="{id4}" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="{id5}" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl></p:cond></p:nextCondLst></p:seq>"#
            ));
        }
        let id_m = next_id;
        next_id += 1;
        extra_root_children.push_str(&format!(
            r#"<p:audio><p:cMediaNode vol="{vol_units}"><p:cTn id="{id_m}" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:endCondLst><p:cond evt="onStopAudio" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst></p:cTn><p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl></p:cMediaNode></p:audio>"#
        ));
    }

    let main_seq_xml = if !seq_children.is_empty() {
        format!(
            r#"<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>{seq_children}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>"#
        )
    } else {
        String::new()
    };
    let bld_xml = if bld_list.is_empty() {
        String::new()
    } else {
        format!("<p:bldLst>{bld_list}</p:bldLst>")
    };
    format!(
        r#"<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>{main_seq_xml}{extra_root_children}</p:childTnLst></p:cTn></p:par></p:tnLst>{bld_xml}</p:timing>"#
    )
}

fn parse_classic_comment_authors(xml: &str) -> HashMap<String, (String, String)> {
    let mut map = HashMap::new();
    let mut r = Reader::from_str(xml);
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                if e.name().as_ref().ends_with("cmAuthor") {
                    if let Some(id) = parse_attr(e, "id") {
                        let name = parse_attr(e, "name").unwrap_or_else(|| "Reviewer".into());
                        let init = parse_attr(e, "initials").unwrap_or_default();
                        map.insert(id, (name, init));
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    map
}

fn parse_modern_comment_authors(xml: &str) -> HashMap<String, (String, String)> {
    let mut map = HashMap::new();
    let mut r = Reader::from_str(xml);
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                if e.name().as_ref().ends_with(":author") || e.name().as_ref() == "author" {
                    if let Some(id) = parse_attr(e, "id") {
                        let name = parse_attr(e, "name").unwrap_or_else(|| "Reviewer".into());
                        let init = parse_attr(e, "initials").unwrap_or_default();
                        map.insert(id, (name, init));
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    map
}

fn parse_classic_slide_comments(
    xml: &str,
    authors: &HashMap<String, (String, String)>,
) -> Vec<PptComment> {
    let mut out = Vec::new();
    let mut r = Reader::from_str(xml);
    let mut in_cm = false;
    let mut in_text = false;
    let mut cur = PptComment::default();
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag.ends_with(":cm") || tag == "cm" {
                    in_cm = true;
                    cur = PptComment::default();
                    let aid = parse_attr(e, "authorId").unwrap_or_default();
                    if let Some((nm, init)) = authors.get(&aid) {
                        cur.author = nm.clone();
                        cur.initials = init.clone();
                    } else {
                        cur.author = "HMS Reviewer".into();
                        cur.initials = "HR".into();
                    }
                    cur.date = parse_attr(e, "dt").unwrap_or_default();
                } else if in_cm && (tag.ends_with(":text") || tag == "text") {
                    in_text = true;
                } else if in_cm && (tag.ends_with(":pos") || tag == "pos") {
                    if let Some(x) = parse_attr(e, "x").and_then(|v| v.parse::<f64>().ok()) {
                        cur.x_pt = (x / 8.0 * 10.0).round() / 10.0;
                    }
                    if let Some(y) = parse_attr(e, "y").and_then(|v| v.parse::<f64>().ok()) {
                        cur.y_pt = (y / 8.0 * 10.0).round() / 10.0;
                    }
                }
            }
            Ok(Event::Empty(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if in_cm && (tag.ends_with(":pos") || tag == "pos") {
                    if let Some(x) = parse_attr(e, "x").and_then(|v| v.parse::<f64>().ok()) {
                        cur.x_pt = (x / 8.0 * 10.0).round() / 10.0;
                    }
                    if let Some(y) = parse_attr(e, "y").and_then(|v| v.parse::<f64>().ok()) {
                        cur.y_pt = (y / 8.0 * 10.0).round() / 10.0;
                    }
                }
            }
            Ok(Event::Text(ref t)) => {
                if in_cm && in_text {
                    cur.text.push_str(t.as_ref());
                }
            }
            Ok(Event::End(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag.ends_with(":text") || tag == "text" {
                    in_text = false;
                } else if (tag.ends_with(":cm") || tag == "cm") && in_cm {
                    if !cur.text.trim().is_empty() {
                        out.push(cur.clone());
                    }
                    in_cm = false;
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

fn parse_modern_slide_comments(
    xml: &str,
    authors: &HashMap<String, (String, String)>,
) -> Vec<PptComment> {
    let mut out = Vec::new();
    let mut r = Reader::from_str(xml);
    let mut in_cm = false;
    let mut in_t = false;
    let mut cur = PptComment::default();
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag.ends_with(":cm") || tag == "cm" {
                    in_cm = true;
                    cur = PptComment::default();
                    let aid = parse_attr(e, "authorId").unwrap_or_default();
                    if let Some((nm, init)) = authors.get(&aid) {
                        cur.author = nm.clone();
                        cur.initials = init.clone();
                    } else {
                        cur.author = "Reviewer".into();
                        cur.initials = "RV".into();
                    }
                    cur.date = parse_attr(e, "created").unwrap_or_default();
                } else if in_cm && (tag.ends_with(":pos") || tag == "pos") {
                    if let Some(x) = parse_attr(e, "x").and_then(|v| v.parse::<f64>().ok()) {
                        cur.x_pt = (x / EMU_PER_PT * 10.0).round() / 10.0;
                    }
                    if let Some(y) = parse_attr(e, "y").and_then(|v| v.parse::<f64>().ok()) {
                        cur.y_pt = (y / EMU_PER_PT * 10.0).round() / 10.0;
                    }
                } else if in_cm && tag == "a:t" {
                    in_t = true;
                }
            }
            Ok(Event::Empty(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if in_cm && (tag.ends_with(":pos") || tag == "pos") {
                    if let Some(x) = parse_attr(e, "x").and_then(|v| v.parse::<f64>().ok()) {
                        cur.x_pt = (x / EMU_PER_PT * 10.0).round() / 10.0;
                    }
                    if let Some(y) = parse_attr(e, "y").and_then(|v| v.parse::<f64>().ok()) {
                        cur.y_pt = (y / EMU_PER_PT * 10.0).round() / 10.0;
                    }
                }
            }
            Ok(Event::Text(ref t)) => {
                if in_cm && in_t {
                    cur.text.push_str(t.as_ref());
                }
            }
            Ok(Event::End(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag == "a:t" {
                    in_t = false;
                } else if (tag.ends_with(":cm") || tag == "cm") && in_cm {
                    if !cur.text.trim().is_empty() {
                        out.push(cur.clone());
                    }
                    in_cm = false;
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

fn parse_theme_accent1(xml: &str) -> String {
    let mut r = Reader::from_str(xml);
    let mut in_accent1 = false;
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) => {
                if e.name().as_ref() == "a:accent1" {
                    in_accent1 = true;
                }
            }
            Ok(Event::Empty(ref e)) => {
                if in_accent1 && e.name().as_ref() == "a:srgbClr" {
                    if let Some(v) = parse_attr(e, "val") {
                        let clean = v.trim().trim_start_matches('#');
                        if clean.len() == 6 {
                            return format!("#{clean}");
                        }
                    }
                }
            }
            Ok(Event::End(ref e)) => {
                if e.name().as_ref() == "a:accent1" {
                    in_accent1 = false;
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    String::new()
}

pub(crate) fn parse_chart_xml(xml: &str) -> PptChartData {
    let mut data = PptChartData::default();
    let mut r = Reader::from_str(xml);
    let mut in_title = false;
    let mut in_ser = false;
    let mut in_tx = false;
    let mut in_cat = false;
    let mut in_val = false;
    let mut in_sp_pr = false;
    let mut in_dlbls = false;
    let mut in_v = false;
    let mut in_at = false;
    let mut cur_ser = PptChartSeries::default();
    let mut cur_cats: Vec<String> = Vec::new();
    let mut cur_text = String::new();
    let mut title_parts: Vec<String> = Vec::new();
    let mut is_bar_chart = false;
    let mut is_area_chart = false;
    let mut is_line_chart = false;
    let mut is_stock_chart = false;
    let mut line_has_markers = false;
    let mut bar_dir = String::new();
    let mut bar_grouping = String::new();
    let mut area_grouping = String::new();
    let mut saw_legend = false;
    let mut in_cat_ax = false;
    let mut in_val_ax = false;
    let mut in_err_bars = false;
    let mut in_trendline = false;
    let mut in_up_down_bars = false;
    let mut in_view_3d = false;
    let mut in_disp_units = false;
    let mut in_bubble_size = false;
    let mut in_xval = false;
    let mut in_dpt = false;
    let mut in_dpt_sp_pr = false;
    let mut cur_dpt = PptChartDataPoint::default();
    let mut cur_val_ax_is_right = false;
    let mut is_surface_chart = false;
    let mut surface_is_3d = false;
    let mut surface_wireframe = false;
    let mut cur_plot_kind = String::new();
    let mut plot_chart_count = 0usize;
    let mut val_ax_count = 0usize;
    let mut in_cust_split = false;
    let mut in_lvl = false;

    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                match tag {
                    "c:barChart" => {
                        is_bar_chart = true;
                        plot_chart_count += 1;
                        cur_plot_kind = "bar".into();
                        if plot_chart_count == 1 {
                            data.chart_type = "bar".into();
                        }
                    }
                    "c:bar3DChart" => {
                        is_bar_chart = true;
                        data.view_3d = true;
                        plot_chart_count += 1;
                        cur_plot_kind = "bar".into();
                        if plot_chart_count == 1 {
                            data.chart_type = "bar".into();
                        }
                    }
                    "c:view3D" => {
                        in_view_3d = true;
                        data.view_3d = true;
                    }
                    "c:dispUnits" if in_val_ax => in_disp_units = true,
                    "c:serLines" => data.series_lines = true,
                    "c:lineChart" | "c:line3DChart" => {
                        plot_chart_count += 1;
                        cur_plot_kind = "line".into();
                        if plot_chart_count == 1 {
                            is_line_chart = true;
                            data.chart_type = "line".into();
                        }
                    }
                    "c:areaChart" | "c:area3DChart" => {
                        plot_chart_count += 1;
                        cur_plot_kind = "area".into();
                        if plot_chart_count == 1 {
                            is_area_chart = true;
                            data.chart_type = "area".into();
                        }
                    }
                    "c:scatterChart" => {
                        plot_chart_count += 1;
                        cur_plot_kind = "scatter".into();
                        data.chart_type = "scatter".into();
                    }
                    "c:bubbleChart" => {
                        plot_chart_count += 1;
                        cur_plot_kind = "bubble".into();
                        data.chart_type = "bubble".into();
                    }
                    "c:radarChart" => data.chart_type = "radar".into(),
                    "c:pieChart" => data.chart_type = "pie".into(),
                    "c:pie3DChart" => {
                        data.chart_type = "pie_3d".into();
                        data.view_3d = true;
                    }
                    "c:ofPieChart" => {
                        data.chart_type = "pie_of_pie".into();
                    }
                    "c:custSplit" => {
                        in_cust_split = true;
                    }
                    "c:secondPiePt" if in_cust_split => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                            if !data.of_pie_custom_split_pts.contains(&v) {
                                data.of_pie_custom_split_pts.push(v);
                            }
                        }
                    }
                    "c:stockChart" => {
                        is_stock_chart = true;
                        data.chart_type = "stock_hlc".into();
                    }
                    "c:surface3DChart" => {
                        is_surface_chart = true;
                        surface_is_3d = true;
                        data.view_3d = true;
                        data.chart_type = "surface3d".into();
                    }
                    "c:surfaceChart" => {
                        is_surface_chart = true;
                        surface_is_3d = false;
                        data.chart_type = "surface".into();
                    }
                    "c:wireframe" if is_surface_chart => {
                        surface_wireframe = parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "c:doughnutChart" => data.chart_type = "doughnut".into(),
                    "c:catAx" => in_cat_ax = true,
                    "c:valAx" => {
                        in_val_ax = true;
                        cur_val_ax_is_right = false;
                        val_ax_count += 1;
                    }
                    "c:legend" => saw_legend = true,
                    "c:dTable" => data.show_data_table = true,
                    "c:dLbls" => in_dlbls = true,
                    "c:title" => {
                        in_title = true;
                        title_parts.clear();
                    }
                    "c:ser" => {
                        in_ser = true;
                        cur_ser = PptChartSeries::default();
                        if plot_chart_count >= 2 {
                            cur_ser.secondary_axis = true;
                            if !cur_plot_kind.is_empty() {
                                cur_ser.chart_type = cur_plot_kind.clone();
                            }
                        }
                        cur_cats.clear();
                    }
                    "c:tx" if in_ser => in_tx = true,
                    "c:cat" if in_ser => in_cat = true,
                    "c:xVal" if in_ser => {
                        in_cat = true;
                        in_xval = true;
                    }
                    "c:val" | "c:yVal" if in_ser => in_val = true,
                    // Empty cells are left out
                    "c:pt" if in_ser && (in_val || in_cat && !in_xval) => {
                        let idx = parse_attr(e, "idx").and_then(|v| v.parse::<usize>().ok());
                        let idx = idx.unwrap_or(0).min(100_000);
                        if in_val {
                            let n = cur_ser.values.len().max(idx);
                            cur_ser.values.resize(n, 0.0);
                        } else if !in_lvl {
                            let n = cur_cats.len().max(idx);
                            cur_cats.resize(n, String::new());
                        }
                    }
                    "c:lvl" => in_lvl = true,
                    "c:bubbleSize" if in_ser => in_bubble_size = true,
                    "c:dPt" if in_ser => {
                        in_dpt = true;
                        in_dpt_sp_pr = false;
                        cur_dpt = PptChartDataPoint::default();
                    }
                    "c:spPr" if in_dpt => in_dpt_sp_pr = true,
                    "c:spPr" if in_ser => in_sp_pr = true,
                    "c:errBars" if in_ser => in_err_bars = true,
                    "c:trendline" if in_ser => in_trendline = true,
                    "c:dropLines" => data.drop_lines = true,
                    "c:hiLowLines" => data.hi_low_lines = true,
                    "c:upDownBars" => {
                        data.up_down_bars = true;
                        in_up_down_bars = true;
                    }
                    "c:v" => {
                        in_v = true;
                        cur_text.clear();
                    }
                    "a:t" if in_title => {
                        in_at = true;
                        cur_text.clear();
                    }
                    _ => {}
                }
            }
            Ok(Event::Empty(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag == "c:barDir" && is_bar_chart {
                    if let Some(v) = parse_attr(e, "val") {
                        bar_dir = v;
                    }
                } else if tag == "c:grouping" && is_bar_chart {
                    if let Some(v) = parse_attr(e, "val") {
                        bar_grouping = v;
                    }
                } else if tag == "c:shape" && is_bar_chart {
                    if let Some(v) = parse_attr(e, "val") {
                        if matches!(
                            v.as_str(),
                            "box" | "cylinder" | "cone" | "coneToMax" | "pyramid" | "pyramidToMax"
                        ) {
                            data.bar_shape = v;
                        }
                    }
                } else if tag == "c:gapDepth" {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                        if v > 0 && v <= 500 {
                            data.gap_depth = v;
                        }
                    }
                } else if tag == "c:grouping" && is_area_chart {
                    if let Some(v) = parse_attr(e, "val") {
                        area_grouping = v;
                    }
                } else if tag == "c:marker" && is_line_chart && !in_ser {
                    if parse_attr(e, "val").as_deref() == Some("1") {
                        line_has_markers = true;
                    }
                } else if tag == "c:legendPos" {
                    saw_legend = true;
                    if let Some(v) = parse_attr(e, "val") {
                        if matches!(v.as_str(), "b" | "t" | "l" | "r" | "tr") {
                            data.legend_pos = v;
                        }
                    }
                } else if tag == "c:showVal"
                    && in_dlbls
                    && parse_attr(e, "val").as_deref() == Some("1")
                {
                    data.show_data_labels = true;
                } else if tag == "c:showCatName"
                    && in_dlbls
                    && parse_attr(e, "val").as_deref() == Some("1")
                {
                    data.data_label_show_cat_name = true;
                    data.show_data_labels = true;
                } else if tag == "c:showSerName"
                    && in_dlbls
                    && parse_attr(e, "val").as_deref() == Some("1")
                {
                    data.data_label_show_ser_name = true;
                    data.show_data_labels = true;
                } else if tag == "c:showPercent"
                    && in_dlbls
                    && parse_attr(e, "val").as_deref() == Some("1")
                {
                    data.data_label_show_percent = true;
                    data.show_data_labels = true;
                } else if tag == "c:showLeaderLines"
                    && in_dlbls
                    && parse_attr(e, "val").as_deref() == Some("1")
                {
                    data.data_label_show_leader_lines = true;
                } else if tag == "c:dLblPos" && in_dlbls {
                    if let Some(v) = parse_attr(e, "val") {
                        if matches!(
                            v.as_str(),
                            "ctr" | "inEnd" | "inBase" | "outEnd" | "bestFit"
                        ) {
                            data.data_label_pos = v;
                        }
                    }
                } else if tag == "c:holeSize" {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                        if (10..=90).contains(&v) && v != 50 {
                            data.doughnut_hole_size = v;
                        }
                    }
                } else if tag == "c:firstSliceAng" {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                        if v > 0 && v <= 360 {
                            data.pie_first_slice_ang = v;
                        }
                    }
                } else if tag == "c:ofPieType" {
                    if parse_attr(e, "val").as_deref() == Some("bar") {
                        data.chart_type = "bar_of_pie".into();
                    } else {
                        data.chart_type = "pie_of_pie".into();
                    }
                } else if tag == "c:splitType" {
                    if let Some(v) = parse_attr(e, "val") {
                        if matches!(v.as_str(), "pos" | "val" | "percent" | "auto" | "cust") {
                            data.of_pie_split_type = v;
                        }
                    }
                } else if tag == "c:splitPos" {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                        if v.is_finite() && v > 0.0 {
                            data.of_pie_split_pos = v;
                        }
                    }
                } else if tag == "c:secondPiePt" && in_cust_split {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                        if !data.of_pie_custom_split_pts.contains(&v) {
                            data.of_pie_custom_split_pts.push(v);
                        }
                    }
                } else if tag == "c:secondPieSize" {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                        if (5..=200).contains(&v) {
                            data.of_pie_second_size = v;
                        }
                    }
                } else if tag == "c:trendlineType" && data.trendline_type.is_empty() {
                    if let Some(v) = parse_attr(e, "val") {
                        if matches!(
                            v.as_str(),
                            "linear" | "exp" | "log" | "poly" | "power" | "movingAvg"
                        ) {
                            data.trendline_type = v;
                        }
                    }
                } else if tag == "c:forward" && in_trendline {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                        if v.is_finite() && v > 0.0 {
                            data.trendline_forward = v;
                        }
                    }
                } else if tag == "c:backward" && in_trendline {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                        if v.is_finite() && v > 0.0 {
                            data.trendline_backward = v;
                        }
                    }
                } else if tag == "c:intercept" && in_trendline {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                        if v.is_finite() {
                            data.trendline_intercept = Some(v);
                        }
                    }
                } else if tag == "c:period" && in_trendline {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                        if v >= 2 {
                            data.trendline_period = v;
                        }
                    }
                } else if tag == "c:majorTickMark"
                    && (in_cat_ax || in_val_ax)
                    && data.major_tick_mark.is_empty()
                {
                    if let Some(v) = parse_attr(e, "val") {
                        if matches!(v.as_str(), "in" | "out" | "cross" | "none") {
                            data.major_tick_mark = v;
                        }
                    }
                } else if tag == "c:minorTickMark"
                    && (in_cat_ax || in_val_ax)
                    && data.minor_tick_mark.is_empty()
                {
                    if let Some(v) = parse_attr(e, "val") {
                        if matches!(v.as_str(), "in" | "out" | "cross" | "none") {
                            data.minor_tick_mark = v;
                        }
                    }
                } else if tag == "c:dropLines" {
                    data.drop_lines = true;
                } else if tag == "c:wireframe" && is_surface_chart {
                    surface_wireframe = parse_attr(e, "val").as_deref() != Some("0");
                } else if tag == "c:hiLowLines" {
                    data.hi_low_lines = true;
                } else if tag == "c:upDownBars" {
                    data.up_down_bars = true;
                } else if tag == "c:gapWidth" && in_up_down_bars {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                        data.up_down_gap_width = v.min(500);
                    }
                } else if tag == "c:dTable" {
                    data.show_data_table = true;
                } else if tag == "c:minorGridlines" {
                    data.minor_gridlines = true;
                } else if tag == "c:gapWidth" && is_bar_chart {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                        data.gap_width = v.min(500);
                    }
                } else if tag == "c:overlap" && is_bar_chart {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<i32>().ok()) {
                        data.overlap = Some(v.clamp(-100, 100));
                    }
                } else if tag == "c:min" && in_val_ax {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                        data.val_min = Some(v);
                    }
                } else if tag == "c:max" && in_val_ax {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                        data.val_max = Some(v);
                    }
                } else if tag == "c:majorUnit" && in_val_ax {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                        if v > 0.0 {
                            data.val_major_unit = Some(v);
                        }
                    }
                } else if tag == "c:numFmt" && in_val_ax {
                    if parse_attr(e, "sourceLinked").as_deref() == Some("0") {
                        if let Some(fc) = parse_attr(e, "formatCode") {
                            if !fc.trim().is_empty() && !fc.eq_ignore_ascii_case("General") {
                                data.val_num_fmt = fc;
                            }
                        }
                    }
                } else if tag == "c:idx" && in_dpt {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                        cur_dpt.idx = v;
                    }
                } else if tag == "c:explosion" && in_dpt {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                        cur_dpt.explosion = v.min(400);
                    }
                } else if tag == "a:srgbClr" && in_dpt && in_dpt_sp_pr {
                    if let Some(v) = parse_attr(e, "val") {
                        let clean = v.trim().trim_start_matches('#');
                        if clean.len() == 6 {
                            cur_dpt.fill_color = format!("#{}", clean.to_ascii_uppercase());
                        }
                    }
                } else if tag == "c:explosion" && in_ser {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                        data.pie_explosion = v.min(400);
                    }
                } else if tag == "c:logBase" && in_val_ax {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                        if (2.0..=1000.0).contains(&v) {
                            data.val_log_base = Some(v);
                        }
                    }
                } else if tag == "c:orientation" && in_val_ax {
                    if parse_attr(e, "val").as_deref() == Some("maxMin") {
                        data.val_reverse_order = true;
                    }
                } else if tag == "c:dispBlanksAs" {
                    if let Some(v) = parse_attr(e, "val") {
                        if matches!(v.as_str(), "gap" | "zero" | "span") {
                            data.disp_blanks_as = v;
                        }
                    }
                } else if tag == "c:showDLblsOverMax" {
                    let v = parse_attr(e, "val").unwrap_or_else(|| "1".to_string());
                    data.show_dlbls_over_max = v != "0" && !v.eq_ignore_ascii_case("false");
                } else if tag == "c:serLines" {
                    data.series_lines = true;
                } else if tag == "c:rotX" && in_view_3d {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<i32>().ok()) {
                        data.view_3d_rot_x = v.clamp(-90, 90);
                    }
                } else if tag == "c:rotY" && in_view_3d {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<i32>().ok()) {
                        data.view_3d_rot_y = v.clamp(0, 360);
                    }
                } else if tag == "c:perspective" && in_view_3d {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                        data.view_3d_perspective = v.min(240);
                    }
                } else if tag == "c:rAngAx" && in_view_3d {
                    let v = parse_attr(e, "val").unwrap_or_else(|| "1".to_string());
                    data.view_3d_right_angle_axes = v != "0" && !v.eq_ignore_ascii_case("false");
                } else if tag == "c:builtInUnit" && in_disp_units {
                    if let Some(v) = parse_attr(e, "val") {
                        if matches!(
                            v.as_str(),
                            "hundreds"
                                | "thousands"
                                | "tenThousands"
                                | "hundredThousands"
                                | "millions"
                                | "tenMillions"
                                | "hundredMillions"
                                | "billions"
                                | "trillions"
                        ) {
                            data.display_units = v;
                        }
                    }
                } else if tag == "c:crosses" && in_cat_ax {
                    if let Some(v) = parse_attr(e, "val") {
                        if matches!(v.as_str(), "min" | "max") {
                            data.cat_axis_crosses = v;
                        }
                    }
                } else if tag == "c:crosses" && in_val_ax {
                    if let Some(v) = parse_attr(e, "val") {
                        if matches!(v.as_str(), "min" | "max") {
                            data.val_axis_crosses = v;
                        }
                    }
                } else if tag == "c:crossBetween" && in_val_ax {
                    if let Some(v) = parse_attr(e, "val") {
                        if matches!(v.as_str(), "between" | "midCat") && v != "between" {
                            data.val_axis_cross_between = v;
                        }
                    }
                } else if tag == "c:axPos" && in_val_ax {
                    if parse_attr(e, "val").as_deref() == Some("r") {
                        cur_val_ax_is_right = true;
                    }
                } else if tag == "c:bubbleScale" {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                        data.bubble_scale = v.min(300);
                    }
                } else if tag == "c:showNegBubbles" {
                    let v = parse_attr(e, "val").unwrap_or_else(|| "1".to_string());
                    data.show_neg_bubbles = v != "0" && !v.eq_ignore_ascii_case("false");
                } else if tag == "c:sizeRepresents" {
                    if let Some(v) = parse_attr(e, "val") {
                        if matches!(v.as_str(), "area" | "w") {
                            data.bubble_size_represents = v;
                        }
                    }
                } else if tag == "c:bubble3D" {
                    let v = parse_attr(e, "val").unwrap_or_else(|| "1".to_string());
                    if v != "0" && !v.eq_ignore_ascii_case("false") {
                        data.bubble_3d = true;
                    }
                } else if tag == "c:errBarType" && in_err_bars && data.err_bar_type.is_empty() {
                    if let Some(v) = parse_attr(e, "val") {
                        if matches!(v.as_str(), "both" | "plus" | "minus") {
                            data.err_bar_type = v;
                        }
                    }
                } else if tag == "c:errValType" && in_err_bars && data.err_bar_val_type.is_empty() {
                    if let Some(v) = parse_attr(e, "val") {
                        if matches!(v.as_str(), "fixedVal" | "percentage" | "stdDev" | "stdErr") {
                            data.err_bar_val_type = v;
                        }
                    }
                } else if tag == "c:val" && in_err_bars {
                    if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                        if v.is_finite() && v >= 0.0 {
                            data.err_bar_val = v;
                        }
                    }
                } else if tag == "c:smooth" && in_ser {
                    let v = parse_attr(e, "val").unwrap_or_else(|| "1".to_string());
                    cur_ser.smooth = v != "0" && !v.eq_ignore_ascii_case("false");
                } else if tag == "a:srgbClr" && in_sp_pr && in_ser && cur_ser.color.is_empty() {
                    if let Some(v) = parse_attr(e, "val") {
                        let clean = v.trim().trim_start_matches('#');
                        if clean.len() == 6 {
                            cur_ser.color = format!("#{clean}");
                        }
                    }
                }
            }
            Ok(Event::Text(ref t)) => {
                if in_v || in_at {
                    cur_text.push_str(t.as_ref());
                }
            }
            Ok(Event::End(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                match tag {
                    "c:custSplit" => in_cust_split = false,
                    "c:catAx" => in_cat_ax = false,
                    "c:valAx" => {
                        in_val_ax = false;
                        in_disp_units = false;
                        cur_val_ax_is_right = false;
                    }
                    "c:view3D" => in_view_3d = false,
                    "c:dispUnits" => in_disp_units = false,
                    "c:trendline" => in_trendline = false,
                    "c:upDownBars" => in_up_down_bars = false,
                    "c:dLbls" => in_dlbls = false,
                    "c:title" => {
                        in_title = false;
                        if !title_parts.is_empty() {
                            let joined = title_parts.join("");
                            if in_cat_ax {
                                data.cat_axis_title = joined;
                            } else if in_val_ax {
                                if cur_val_ax_is_right {
                                    data.secondary_val_axis_title = joined;
                                } else if matches!(data.chart_type.as_str(), "scatter" | "bubble")
                                    && val_ax_count == 1
                                    && data.cat_axis_title.is_empty()
                                {
                                    data.cat_axis_title = joined;
                                } else {
                                    data.val_axis_title = joined;
                                }
                            } else if data.title.is_empty() {
                                data.title = joined;
                            }
                        }
                        title_parts.clear();
                    }
                    "a:t" if in_at => {
                        in_at = false;
                        if in_title {
                            title_parts.push(cur_text.clone());
                        }
                        cur_text.clear();
                    }
                    "c:v" if in_v => {
                        in_v = false;
                        let val_str = cur_text.trim().to_string();
                        if in_title && !in_ser {
                            title_parts.push(val_str);
                        } else if in_ser && in_tx {
                            cur_ser.name = val_str;
                        } else if in_ser && in_cat {
                            if in_xval {
                                if let Ok(xn) = val_str.parse::<f64>() {
                                    cur_ser.x_values.push(xn);
                                }
                            }
                            cur_cats.push(val_str);
                        } else if in_ser && in_val {
                            let num = val_str.parse::<f64>().unwrap_or(0.0);
                            cur_ser.values.push(num);
                        } else if in_ser && in_bubble_size {
                            let num = val_str.parse::<f64>().unwrap_or(1.0);
                            cur_ser.bubble_sizes.push(num);
                        }
                        cur_text.clear();
                    }
                    "c:tx" => in_tx = false,
                    "c:lvl" => in_lvl = false,
                    "c:cat" => in_cat = false,
                    "c:xVal" => {
                        in_cat = false;
                        in_xval = false;
                    }
                    "c:val" | "c:yVal" => in_val = false,
                    "c:bubbleSize" => in_bubble_size = false,
                    "c:spPr" if in_dpt_sp_pr => in_dpt_sp_pr = false,
                    "c:dPt" if in_dpt => {
                        in_dpt = false;
                        in_dpt_sp_pr = false;
                        cur_ser.data_points.push(std::mem::take(&mut cur_dpt));
                    }
                    "c:spPr" => in_sp_pr = false,
                    "c:errBars" => in_err_bars = false,
                    "c:ser" if in_ser => {
                        in_ser = false;
                        if data.categories.is_empty() && !cur_cats.is_empty() {
                            data.categories = cur_cats.clone();
                        }
                        data.series.push(std::mem::take(&mut cur_ser));
                    }
                    _ => {}
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    if is_bar_chart {
        if bar_dir == "bar" {
            data.chart_type = match bar_grouping.as_str() {
                "stacked" => "bar_h_stacked".into(),
                "percentStacked" => "bar_h_percent".into(),
                _ => "bar_h".into(),
            };
        } else if bar_grouping == "stacked" {
            data.chart_type = "bar_stacked".into();
        } else if bar_grouping == "percentStacked" {
            data.chart_type = "bar_percent".into();
        }
    } else if is_area_chart {
        if area_grouping == "stacked" {
            data.chart_type = "area_stacked".into();
        } else if area_grouping == "percentStacked" {
            data.chart_type = "area_percent".into();
        }
    } else if is_line_chart && line_has_markers {
        data.chart_type = "line_markers".into();
    } else if is_stock_chart {
        data.chart_type = if data.up_down_bars || data.series.len() >= 4 {
            "stock_ohlc".into()
        } else {
            "stock_hlc".into()
        };
    } else if is_surface_chart {
        data.chart_type = match (surface_is_3d, surface_wireframe) {
            (true, true) => "surface3d_wireframe".into(),
            (true, false) => "surface3d".into(),
            (false, true) => "surface_wireframe".into(),
            (false, false) => "surface".into(),
        };
    }
    if !saw_legend {
        data.legend_pos = "none".into();
    }
    data
}

pub(crate) fn xlsx_col_letter(mut idx: usize) -> String {
    let mut chars = Vec::new();
    loop {
        chars.push((b'A' + (idx % 26) as u8) as char);
        if idx < 26 {
            break;
        }
        idx = idx / 26 - 1;
    }
    chars.into_iter().rev().collect()
}

/// The workbook of a chart. `numbers`: the categories are numbers or dates.
pub(crate) fn build_embedded_chart_xlsx(
    chart: &PptChartData,
    numbers: bool,
) -> Result<Vec<u8>, String> {
    let mut buf = Cursor::new(Vec::<u8>::new());
    {
        let mut zw = ZipWriter::new(&mut buf);
        let opts =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
        zw.start_file("[Content_Types].xml", opts)
            .map_err(|e| e.to_string())?;
        zw.write_all(
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>"#,
        )
        .map_err(|e| e.to_string())?;
        zw.start_file("_rels/.rels", opts)
            .map_err(|e| e.to_string())?;
        zw.write_all(
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
        )
        .map_err(|e| e.to_string())?;
        zw.start_file("xl/workbook.xml", opts)
            .map_err(|e| e.to_string())?;
        zw.write_all(
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        )
        .map_err(|e| e.to_string())?;
        zw.start_file("xl/_rels/workbook.xml.rels", opts)
            .map_err(|e| e.to_string())?;
        zw.write_all(
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#,
        )
        .map_err(|e| e.to_string())?;
        zw.start_file("xl/styles.xml", opts)
            .map_err(|e| e.to_string())?;
        zw.write_all(
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>"#,
        )
        .map_err(|e| e.to_string())?;

        let mut rows_xml =
            String::from(r#"<row r="1"><c r="A1" t="inlineStr"><is><t>Category</t></is></c>"#);
        for (si, ser) in chart.series.iter().enumerate() {
            let col = xlsx_col_letter(si + 1);
            let sname = if ser.name.trim().is_empty() {
                format!("Series {}", si + 1)
            } else {
                ser.name.trim().to_string()
            };
            rows_xml.push_str(&format!(
                r#"<c r="{col}1" t="inlineStr"><is><t>{}</t></is></c>"#,
                xml_escape(&sname)
            ));
        }
        rows_xml.push_str("</row>");
        let max_rows = chart.categories.len().max(
            chart
                .series
                .iter()
                .map(|s| s.values.len())
                .max()
                .unwrap_or(0),
        );
        for ri in 0..max_rows {
            let rnum = ri + 2;
            let cat = chart.categories.get(ri).map(|s| s.as_str()).unwrap_or("");
            let number = cat.trim().parse::<f64>().ok().filter(|_| numbers);
            rows_xml.push_str(&match number {
                Some(n) => format!(r#"<row r="{rnum}"><c r="A{rnum}"><v>{n}</v></c>"#),
                None => format!(
                    r#"<row r="{rnum}"><c r="A{rnum}" t="inlineStr"><is><t>{}</t></is></c>"#,
                    xml_escape(cat)
                ),
            });
            for (si, ser) in chart.series.iter().enumerate() {
                if let Some(&v) = ser.values.get(ri) {
                    let col = xlsx_col_letter(si + 1);
                    let num_s = if v.is_finite() {
                        format!("{v}")
                    } else {
                        "0".to_string()
                    };
                    rows_xml.push_str(&format!(r#"<c r="{col}{rnum}"><v>{num_s}</v></c>"#));
                }
            }
            rows_xml.push_str("</row>");
        }
        let sheet_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{rows_xml}</sheetData></worksheet>"#
        );
        zw.start_file("xl/worksheets/sheet1.xml", opts)
            .map_err(|e| e.to_string())?;
        zw.write_all(sheet_xml.as_bytes())
            .map_err(|e| e.to_string())?;
        zw.finish().map_err(|e| e.to_string())?;
    }
    Ok(buf.into_inner())
}

fn build_notes_master_xml(header: &str, footer: &str, date: &str) -> String {
    let hdr_run = if header.trim().is_empty() {
        r#"<a:endParaRPr lang="en-US"/>"#.to_string()
    } else {
        format!(
            r#"<a:r><a:rPr lang="en-US"/><a:t>{}</a:t></a:r>"#,
            xml_escape(header.trim())
        )
    };
    let dt_run = if date.trim().is_empty() {
        r#"<a:endParaRPr lang="en-US"/>"#.to_string()
    } else {
        format!(
            r#"<a:r><a:rPr lang="en-US"/><a:t>{}</a:t></a:r>"#,
            xml_escape(date.trim())
        )
    };
    let ftr_run = if footer.trim().is_empty() {
        r#"<a:endParaRPr lang="en-US"/>"#.to_string()
    } else {
        format!(
            r#"<a:r><a:rPr lang="en-US"/><a:t>{}</a:t></a:r>"#,
            xml_escape(footer.trim())
        )
    };
    let mut hf_shapes = String::new();
    let mut next_id = 4u32;
    if !header.trim().is_empty() {
        hf_shapes.push_str(&format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="{next_id}" name="Header Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="hdr" sz="quarter"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2971800" cy="458788"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"/><a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle><a:p>{hdr_run}</a:p></p:txBody></p:sp>"#
        ));
        next_id += 1;
    }
    if !date.trim().is_empty() {
        hf_shapes.push_str(&format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="{next_id}" name="Date Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="dt" idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="3884613" y="0"/><a:ext cx="2971800" cy="458788"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"/><a:lstStyle><a:lvl1pPr algn="r"><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle><a:p>{dt_run}</a:p></p:txBody></p:sp>"#
        ));
        next_id += 1;
    }
    if !footer.trim().is_empty() {
        hf_shapes.push_str(&format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="{next_id}" name="Footer Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ftr" sz="quarter" idx="4"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="8685212"/><a:ext cx="2971800" cy="458788"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"/><a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle><a:p>{ftr_run}</a:p></p:txBody></p:sp>"#
        ));
    }
    let hf_tag =
        if !header.trim().is_empty() || !footer.trim().is_empty() || !date.trim().is_empty() {
            let hdr_v = if header.trim().is_empty() {
                r#" hdr="0""#
            } else {
                ""
            };
            let dt_v = if date.trim().is_empty() {
                r#" dt="0""#
            } else {
                ""
            };
            let ftr_v = if footer.trim().is_empty() {
                r#" ftr="0""#
            } else {
                ""
            };
            format!("<p:hf{hdr_v}{dt_v}{ftr_v}/>")
        } else {
            String::new()
        };
    format!(
        concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            r#"<p:notesMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">"#,
            r#"<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>"#,
            r#"<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>"#,
            r#"<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>"#,
            r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>"#,
            r#"<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="3"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4457700"/><a:ext cx="5486400" cy="4114800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="vi-VN"/></a:p></p:txBody></p:sp>"#,
            "{}",
            r#"</p:spTree></p:cSld>"#,
            r#"<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>"#,
            "{}",
            r#"<p:notesStyle><a:lvl1pPr marL="0" algn="l"><a:defRPr sz="1200"/></a:lvl1pPr></p:notesStyle>"#,
            r#"</p:notesMaster>"#,
        ),
        hf_shapes, hf_tag
    )
}

fn build_handout_master_xml(header: &str, footer: &str, date: &str) -> String {
    let hdr_run = if header.trim().is_empty() {
        r#"<a:endParaRPr lang="en-US"/>"#.to_string()
    } else {
        format!(
            r#"<a:r><a:rPr lang="en-US"/><a:t>{}</a:t></a:r>"#,
            xml_escape(header.trim())
        )
    };
    let dt_run = if date.trim().is_empty() {
        r#"<a:endParaRPr lang="en-US"/>"#.to_string()
    } else {
        format!(
            r#"<a:r><a:rPr lang="en-US"/><a:t>{}</a:t></a:r>"#,
            xml_escape(date.trim())
        )
    };
    let ftr_run = if footer.trim().is_empty() {
        r#"<a:endParaRPr lang="en-US"/>"#.to_string()
    } else {
        format!(
            r#"<a:r><a:rPr lang="en-US"/><a:t>{}</a:t></a:r>"#,
            xml_escape(footer.trim())
        )
    };
    let hdr_vis = if header.trim().is_empty() {
        r#" hdr="0""#
    } else {
        ""
    };
    let dt_vis = if date.trim().is_empty() {
        r#" dt="0""#
    } else {
        ""
    };
    let ftr_vis = if footer.trim().is_empty() {
        r#" ftr="0""#
    } else {
        ""
    };
    format!(
        concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            r#"<p:handoutMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">"#,
            r#"<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>"#,
            r#"<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>"#,
            r#"<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>"#,
            r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Header Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="hdr" sz="quarter"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2971800" cy="458788"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"/><a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle><a:p>{}</a:p></p:txBody></p:sp>"#,
            r#"<p:sp><p:nvSpPr><p:cNvPr id="3" name="Date Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="dt" sz="quarter" idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="3884613" y="0"/><a:ext cx="2971800" cy="458788"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"/><a:lstStyle><a:lvl1pPr algn="r"><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle><a:p>{}</a:p></p:txBody></p:sp>"#,
            r#"<p:sp><p:nvSpPr><p:cNvPr id="4" name="Footer Placeholder 3"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ftr" sz="quarter" idx="2"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="8685213"/><a:ext cx="2971800" cy="458787"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0" anchor="b"/><a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle><a:p>{}</a:p></p:txBody></p:sp>"#,
            r#"<p:sp><p:nvSpPr><p:cNvPr id="5" name="Slide Number Placeholder 4"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="3884613" y="8685213"/><a:ext cx="2971800" cy="458787"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0" anchor="b"/><a:lstStyle><a:lvl1pPr algn="r"><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle><a:p><a:fld id="{{7D376533-EAAD-472B-9904-BC4DA2BF603B}}" type="slidenum"><a:rPr lang="en-US" smtClean="0"/><a:t>&lt;#&gt;</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>"#,
            r#"</p:spTree></p:cSld>"#,
            r#"<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>"#,
            r#"<p:hf{}{}{}/>"#,
            r#"</p:handoutMaster>"#,
        ),
        hdr_run, dt_run, ftr_run, hdr_vis, dt_vis, ftr_vis
    )
}

fn parse_handout_master_xml(xml: &str) -> (String, String, String) {
    let mut r = Reader::from_str(xml);
    let mut cur_ph = String::new();
    let mut in_at = false;
    let mut hdr = String::new();
    let mut ftr = String::new();
    let mut dt = String::new();
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag == "p:sp" {
                    cur_ph.clear();
                } else if tag == "p:ph" {
                    cur_ph = parse_attr(e, "type").unwrap_or_default();
                } else if tag == "a:t" {
                    in_at = true;
                }
            }
            Ok(Event::Empty(ref e)) => {
                if e.name().as_ref() == "p:ph" {
                    cur_ph = parse_attr(e, "type").unwrap_or_default();
                }
            }
            Ok(Event::Text(ref t)) => {
                if in_at {
                    match cur_ph.as_str() {
                        "hdr" => hdr.push_str(t.as_ref()),
                        "ftr" => ftr.push_str(t.as_ref()),
                        "dt" => dt.push_str(t.as_ref()),
                        _ => {}
                    }
                }
            }
            Ok(Event::End(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag == "a:t" {
                    in_at = false;
                } else if tag == "p:sp" {
                    cur_ph.clear();
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    (
        hdr.trim().to_string(),
        ftr.trim().to_string(),
        dt.trim().to_string(),
    )
}

fn build_axis_title_xml(text: &str) -> String {
    let t = text.trim();
    if t.is_empty() {
        return String::new();
    }
    format!(
        r#"<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:rPr lang="vi-VN" sz="1000"/><a:t>{}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>"#,
        xml_escape(t)
    )
}

fn build_chart_xml(chart: &PptChartData) -> String {
    const PALETTE: [&str; 6] = ["C43E1C", "185ABD", "0F766E", "D97706", "7C3AED", "2563EB"];
    let ctype = match chart.chart_type.trim().to_ascii_lowercase().as_str() {
        "bar_h" => "bar_h",
        "bar_h_stacked" => "bar_h_stacked",
        "bar_h_percent" => "bar_h_percent",
        "bar_stacked" => "bar_stacked",
        "bar_percent" => "bar_percent",
        "line" => "line",
        "line_markers" => "line_markers",
        "area" => "area",
        "area_stacked" => "area_stacked",
        "area_percent" => "area_percent",
        "scatter" => "scatter",
        "bubble" => "bubble",
        "radar" => "radar",
        "pie" => "pie",
        "pie_3d" | "pie3d" => "pie_3d",
        "pie_of_pie" | "pieofpie" => "pie_of_pie",
        "surface3d" | "surface_3d" => "surface3d",
        "surface3d_wireframe" | "surface_3d_wireframe" => "surface3d_wireframe",
        "surface" => "surface",
        "surface_wireframe" => "surface_wireframe",
        "bar_of_pie" | "barofpie" => "bar_of_pie",
        "stock_ohlc" | "stockohlc" => "stock_ohlc",
        "stock_hlc" | "stockhlc" | "stock" => "stock_hlc",
        "doughnut" => "doughnut",
        _ => "bar",
    };
    let title_xml = if !chart.title.trim().is_empty() {
        format!(
            r#"<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="vi-VN" sz="1400" b="1"/><a:t>{}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>"#,
            xml_escape(chart.title.trim())
        )
    } else {
        r#"<c:autoTitleDeleted val="1"/>"#.to_string()
    };
    let dlbls_xml = if chart.show_data_labels
        || chart.data_label_show_cat_name
        || chart.data_label_show_ser_name
        || chart.data_label_show_percent
        || chart.data_label_show_leader_lines
        || !chart.data_label_pos.trim().is_empty()
    {
        let pos_allowed = matches!(
            (ctype, chart.data_label_pos.trim()),
            (
                "pie" | "pie_3d" | "pie_of_pie" | "bar_of_pie",
                "ctr" | "inEnd" | "outEnd" | "bestFit"
            ) | ("bar" | "bar_h", "ctr" | "inEnd" | "inBase" | "outEnd")
                | (
                    "bar_stacked" | "bar_percent" | "bar_h_stacked" | "bar_h_percent",
                    "ctr" | "inEnd" | "inBase",
                )
                | (
                    "line" | "line_markers" | "scatter",
                    "b" | "ctr" | "l" | "r" | "t"
                )
        );
        let pos_xml = if pos_allowed {
            format!(r#"<c:dLblPos val="{}"/>"#, chart.data_label_pos.trim())
        } else {
            String::new()
        };
        let sv = if chart.show_data_labels { "1" } else { "0" };
        let sc = if chart.data_label_show_cat_name {
            "1"
        } else {
            "0"
        };
        let ss = if chart.data_label_show_ser_name {
            "1"
        } else {
            "0"
        };
        let sp = if chart.data_label_show_percent {
            "1"
        } else {
            "0"
        };
        let ll = if chart.data_label_show_leader_lines {
            r#"<c:showLeaderLines val="1"/>"#
        } else {
            ""
        };
        format!(
            r#"<c:dLbls>{pos_xml}<c:showLegendKey val="0"/><c:showVal val="{sv}"/><c:showCatName val="{sc}"/><c:showSerName val="{ss}"/><c:showPercent val="{sp}"/><c:showBubbleSize val="0"/>{ll}</c:dLbls>"#
        )
    } else {
        String::new()
    };
    let has_combo_secondary = ctype != "bubble"
        && ctype != "scatter"
        && ctype != "pie"
        && ctype != "pie_3d"
        && ctype != "pie_of_pie"
        && ctype != "bar_of_pie"
        && ctype != "stock_ohlc"
        && ctype != "stock_hlc"
        && ctype != "doughnut"
        && ctype != "radar"
        && !chart.view_3d
        && chart.series.iter().any(|s| s.secondary_axis)
        && chart.series.iter().any(|s| !s.secondary_axis);
    let mut series_xml = String::new();
    let mut secondary_series_xml = String::new();
    for (si, ser) in chart.series.iter().enumerate() {
        let ser_is_sec = has_combo_secondary && ser.secondary_axis;
        let eff_ctype = if ser_is_sec {
            let sct = ser.chart_type.trim();
            if matches!(sct, "line" | "line_markers") {
                sct
            } else {
                "line_markers"
            }
        } else {
            ctype
        };
        let fallback_hex = PALETTE[si % PALETTE.len()];
        let chex = {
            let clean = ser.color.trim().trim_start_matches('#');
            if clean.len() == 6 {
                clean.to_string()
            } else {
                fallback_hex.to_string()
            }
        };
        let sp_pr = if matches!(eff_ctype, "stock_ohlc" | "stock_hlc") {
            r#"<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>"#.to_string()
        } else if eff_ctype == "line" {
            format!(
                r#"<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="{}"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>"#,
                xml_escape(&chex)
            )
        } else if matches!(eff_ctype, "line_markers" | "scatter" | "radar") {
            format!(
                r#"<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="{}"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="6"/></c:marker>"#,
                xml_escape(&chex)
            )
        } else if matches!(
            eff_ctype,
            "pie" | "pie_3d" | "pie_of_pie" | "bar_of_pie" | "doughnut"
        ) {
            String::new()
        } else if eff_ctype == "bubble" {
            format!(
                r#"<c:spPr><a:solidFill><a:srgbClr val="{}"><a:alpha val="78000"/></a:srgbClr></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="{}"/></a:solidFill></a:ln></c:spPr>"#,
                xml_escape(&chex),
                xml_escape(&chex)
            )
        } else {
            format!(
                r#"<c:spPr><a:solidFill><a:srgbClr val="{}"/></a:solidFill></c:spPr>"#,
                xml_escape(&chex)
            )
        };
        let mut val_pts = String::new();
        for (vi, &v) in ser.values.iter().enumerate() {
            let num_s = if v.is_finite() {
                format!("{v}")
            } else {
                "0".to_string()
            };
            val_pts.push_str(&format!(r#"<c:pt idx="{vi}"><c:v>{num_s}</c:v></c:pt>"#));
        }
        let sname = if ser.name.trim().is_empty() {
            format!("Series {}", si + 1)
        } else {
            ser.name.trim().to_string()
        };
        let trend_xml = if si == 0
            && !matches!(
                ctype,
                "pie" | "pie_3d" | "pie_of_pie" | "bar_of_pie" | "doughnut" | "radar"
            )
            && !chart.trendline_type.trim().is_empty()
        {
            let tt = match chart.trendline_type.trim() {
                "exp" => "exp",
                "log" => "log",
                "poly" => "poly",
                "power" => "power",
                "movingAvg" => "movingAvg",
                _ => "linear",
            };
            let order_xml = if tt == "poly" {
                r#"<c:order val="2"/>"#
            } else {
                ""
            };
            let period_xml = if tt == "movingAvg" && chart.trendline_period >= 2 {
                format!(r#"<c:period val="{}"/>"#, chart.trendline_period.min(255))
            } else {
                String::new()
            };
            let fwd_xml = if chart.trendline_forward.is_finite() && chart.trendline_forward > 0.0 {
                format!(r#"<c:forward val="{}"/>"#, chart.trendline_forward)
            } else {
                String::new()
            };
            let bwd_xml = if chart.trendline_backward.is_finite() && chart.trendline_backward > 0.0
            {
                format!(r#"<c:backward val="{}"/>"#, chart.trendline_backward)
            } else {
                String::new()
            };
            let icpt_xml = if !matches!(tt, "log" | "power" | "movingAvg") {
                match chart.trendline_intercept.filter(|v| v.is_finite()) {
                    Some(v) => format!(r#"<c:intercept val="{v}"/>"#),
                    None => String::new(),
                }
            } else {
                String::new()
            };
            format!(
                r#"<c:trendline><c:trendlineType val="{tt}"/>{order_xml}{period_xml}{fwd_xml}{bwd_xml}{icpt_xml}<c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>"#
            )
        } else {
            String::new()
        };
        if eff_ctype == "bubble" {
            let mut x_pts = String::new();
            let mut b_pts = String::new();
            let n_pts = ser
                .values
                .len()
                .max(ser.x_values.len())
                .max(chart.categories.len());
            for xi in 0..n_pts {
                let x_num = ser
                    .x_values
                    .get(xi)
                    .copied()
                    .filter(|v| v.is_finite())
                    .or_else(|| {
                        chart
                            .categories
                            .get(xi)
                            .and_then(|s| s.trim().parse::<f64>().ok())
                            .filter(|v| v.is_finite())
                    })
                    .unwrap_or((xi + 1) as f64);
                let b_sz = ser
                    .bubble_sizes
                    .get(xi)
                    .copied()
                    .filter(|v| v.is_finite() && *v > 0.0)
                    .unwrap_or(10.0);
                x_pts.push_str(&format!(r#"<c:pt idx="{xi}"><c:v>{x_num}</c:v></c:pt>"#));
                b_pts.push_str(&format!(r#"<c:pt idx="{xi}"><c:v>{b_sz}</c:v></c:pt>"#));
            }
            let b3d = if chart.bubble_3d { "1" } else { "0" };
            series_xml.push_str(&format!(
                r#"<c:ser><c:idx val="{si}"/><c:order val="{si}"/><c:tx><c:v>{}</c:v></c:tx>{sp_pr}<c:invertIfNegative val="0"/><c:xVal><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="{n_pts}"/>{x_pts}</c:numLit></c:xVal><c:yVal><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="{}"/>{val_pts}</c:numLit></c:yVal><c:bubbleSize><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="{n_pts}"/>{b_pts}</c:numLit></c:bubbleSize><c:bubble3D val="{b3d}"/></c:ser>"#,
                xml_escape(&sname),
                ser.values.len()
            ));
        } else if eff_ctype == "scatter" {
            let mut x_pts = String::new();
            let x_len = ser.values.len().max(chart.categories.len());
            for xi in 0..x_len {
                let x_num = ser
                    .x_values
                    .get(xi)
                    .copied()
                    .filter(|v| v.is_finite())
                    .or_else(|| {
                        chart
                            .categories
                            .get(xi)
                            .and_then(|s| s.trim().parse::<f64>().ok())
                            .filter(|v| v.is_finite())
                    })
                    .unwrap_or((xi + 1) as f64);
                x_pts.push_str(&format!(r#"<c:pt idx="{xi}"><c:v>{x_num}</c:v></c:pt>"#));
            }
            let smooth_xml = if ser.smooth {
                r#"<c:smooth val="1"/>"#
            } else {
                ""
            };
            series_xml.push_str(&format!(
                r#"<c:ser><c:idx val="{si}"/><c:order val="{si}"/><c:tx><c:v>{}</c:v></c:tx>{sp_pr}{trend_xml}<c:xVal><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="{x_len}"/>{x_pts}</c:numLit></c:xVal><c:yVal><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="{}"/>{val_pts}</c:numLit></c:yVal>{smooth_xml}</c:ser>"#,
                xml_escape(&sname),
                ser.values.len()
            ));
        } else {
            let mut cat_pts = String::new();
            for (ci, cat) in chart.categories.iter().enumerate() {
                cat_pts.push_str(&format!(
                    r#"<c:pt idx="{ci}"><c:v>{}</c:v></c:pt>"#,
                    xml_escape(cat)
                ));
            }
            let col_ltr = xlsx_col_letter(si + 1);
            let last_cat_row = (chart.categories.len() + 1).max(2);
            let last_val_row = (ser.values.len() + 1).max(2);
            let cat_xml = if chart.categories.is_empty() {
                r#"<c:cat><c:strLit><c:ptCount val="0"/></c:strLit></c:cat>"#.to_string()
            } else {
                format!(
                    r#"<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${last_cat_row}</c:f><c:strCache><c:ptCount val="{}"/>{cat_pts}</c:strCache></c:strRef></c:cat>"#,
                    chart.categories.len()
                )
            };
            let val_xml = if ser.values.is_empty() {
                r#"<c:val><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numLit></c:val>"#.to_string()
            } else {
                format!(
                    r#"<c:val><c:numRef><c:f>Sheet1!${col_ltr}$2:${col_ltr}${last_val_row}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="{}"/>{val_pts}</c:numCache></c:numRef></c:val>"#,
                    ser.values.len()
                )
            };
            let expl_xml = if matches!(ctype, "pie" | "pie_3d" | "pie_of_pie" | "bar_of_pie")
                && chart.pie_explosion > 0
            {
                format!(r#"<c:explosion val="{}"/>"#, chart.pie_explosion.min(400))
            } else {
                String::new()
            };
            let mut dpt_xml = String::new();
            for dp in &ser.data_points {
                let dhex = dp.fill_color.trim().trim_start_matches('#');
                let has_col = dhex.len() == 6 && dhex.chars().all(|c| c.is_ascii_hexdigit());
                let has_exp = dp.explosion > 0;
                if has_col || has_exp {
                    let b3d_tag = if matches!(
                        ctype,
                        "pie" | "pie_3d" | "pie_of_pie" | "bar_of_pie" | "doughnut"
                    ) {
                        r#"<c:bubble3D val="0"/>"#
                    } else {
                        ""
                    };
                    let dp_exp = if has_exp {
                        format!(r#"<c:explosion val="{}"/>"#, dp.explosion.min(400))
                    } else {
                        String::new()
                    };
                    let dp_sp = if has_col {
                        format!(
                            r#"<c:spPr><a:solidFill><a:srgbClr val="{}"/></a:solidFill></c:spPr>"#,
                            dhex.to_ascii_uppercase()
                        )
                    } else {
                        String::new()
                    };
                    dpt_xml.push_str(&format!(
                        r#"<c:dPt><c:idx val="{}"/>{b3d_tag}{dp_exp}{dp_sp}</c:dPt>"#,
                        dp.idx
                    ));
                }
            }
            let err_xml = if si == 0
                && !matches!(
                    ctype,
                    "pie" | "pie_3d" | "pie_of_pie" | "bar_of_pie" | "doughnut" | "radar"
                )
                && !chart.err_bar_type.trim().is_empty()
            {
                let ebt = match chart.err_bar_type.trim() {
                    "plus" => "plus",
                    "minus" => "minus",
                    _ => "both",
                };
                let evt = match chart.err_bar_val_type.trim() {
                    "percentage" => "percentage",
                    "stdDev" => "stdDev",
                    "stdErr" => "stdErr",
                    _ => "fixedVal",
                };
                let dir_xml = if matches!(ctype, "bar_h" | "bar_h_stacked" | "bar_h_percent") {
                    r#"<c:errDir val="x"/>"#
                } else if matches!(
                    ctype,
                    "line" | "line_markers" | "area" | "area_stacked" | "area_percent"
                ) {
                    r#"<c:errDir val="y"/>"#
                } else {
                    ""
                };
                let val_tag = if evt != "stdErr" {
                    let v = if chart.err_bar_val > 0.0 && chart.err_bar_val.is_finite() {
                        chart.err_bar_val
                    } else if evt == "stdDev" {
                        1.0
                    } else {
                        5.0
                    };
                    format!(r#"<c:val val="{v}"/>"#)
                } else {
                    String::new()
                };
                format!(
                    r#"<c:errBars>{dir_xml}<c:errBarType val="{ebt}"/><c:errValType val="{evt}"/><c:noEndCap val="0"/>{val_tag}</c:errBars>"#
                )
            } else {
                String::new()
            };
            let smooth_xml = if matches!(eff_ctype, "stock_ohlc" | "stock_hlc") {
                r#"<c:smooth val="0"/>"#
            } else if ser.smooth && matches!(eff_ctype, "line" | "line_markers") {
                r#"<c:smooth val="1"/>"#
            } else {
                ""
            };
            let is_surface_ser = matches!(
                eff_ctype,
                "surface3d" | "surface3d_wireframe" | "surface" | "surface_wireframe"
            );
            let ser_frag = if is_surface_ser {
                format!(
                    r#"<c:ser><c:idx val="{si}"/><c:order val="{si}"/><c:tx><c:strRef><c:f>Sheet1!${col_ltr}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{}</c:v></c:pt></c:strCache></c:strRef></c:tx>{cat_xml}{val_xml}</c:ser>"#,
                    xml_escape(&sname)
                )
            } else {
                format!(
                    r#"<c:ser><c:idx val="{si}"/><c:order val="{si}"/><c:tx><c:strRef><c:f>Sheet1!${col_ltr}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{}</c:v></c:pt></c:strCache></c:strRef></c:tx>{sp_pr}{expl_xml}{dpt_xml}{trend_xml}{err_xml}{cat_xml}{val_xml}{smooth_xml}</c:ser>"#,
                    xml_escape(&sname)
                )
            };
            if ser_is_sec {
                secondary_series_xml.push_str(&ser_frag);
            } else {
                series_xml.push_str(&ser_frag);
            }
        }
    }
    let cat_t_xml = build_axis_title_xml(&chart.cat_axis_title);
    let val_t_xml = build_axis_title_xml(&chart.val_axis_title);
    let minor_grid_xml = if chart.minor_gridlines {
        "<c:minorGridlines/>"
    } else {
        ""
    };
    let val_scaling_xml = {
        let mut s = String::from("<c:scaling>");
        if let Some(lb) = chart
            .val_log_base
            .filter(|v| v.is_finite() && (2.0..=1000.0).contains(v))
        {
            s.push_str(&format!(r#"<c:logBase val="{lb}"/>"#));
        }
        let orient = if chart.val_reverse_order {
            "maxMin"
        } else {
            "minMax"
        };
        s.push_str(&format!(r#"<c:orientation val="{orient}"/>"#));
        if let Some(mx) = chart.val_max.filter(|v| v.is_finite()) {
            s.push_str(&format!(r#"<c:max val="{mx}"/>"#));
        }
        if let Some(mn) = chart.val_min.filter(|v| v.is_finite()) {
            s.push_str(&format!(r#"<c:min val="{mn}"/>"#));
        }
        s.push_str("</c:scaling>");
        s
    };
    let val_numfmt_xml = if !chart.val_num_fmt.trim().is_empty() {
        format!(
            r#"<c:numFmt formatCode="{}" sourceLinked="0"/>"#,
            xml_escape(chart.val_num_fmt.trim())
        )
    } else {
        String::new()
    };
    let val_major_unit_xml = match chart.val_major_unit.filter(|v| v.is_finite() && *v > 0.0) {
        Some(mu) => format!(r#"<c:majorUnit val="{mu}"/>"#),
        None => String::new(),
    };
    let dtable_xml = if chart.show_data_table
        && !matches!(
            ctype,
            "pie" | "pie_3d" | "pie_of_pie" | "bar_of_pie" | "doughnut" | "scatter" | "radar"
        ) {
        r#"<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="1"/></c:dTable>"#
    } else {
        ""
    };
    let maj_tm_xml = match chart.major_tick_mark.trim() {
        "in" | "out" | "cross" | "none" => format!(
            r#"<c:majorTickMark val="{}"/>"#,
            chart.major_tick_mark.trim()
        ),
        _ => String::new(),
    };
    let min_tm_xml = match chart.minor_tick_mark.trim() {
        "in" | "out" | "cross" | "none" => format!(
            r#"<c:minorTickMark val="{}"/>"#,
            chart.minor_tick_mark.trim()
        ),
        _ => String::new(),
    };
    let tick_marks_xml = format!("{maj_tm_xml}{min_tm_xml}");
    let drop_lines_xml = if chart.drop_lines {
        "<c:dropLines/>"
    } else {
        ""
    };
    let hi_low_xml = if chart.hi_low_lines {
        "<c:hiLowLines/>"
    } else {
        ""
    };
    let up_down_xml = if chart.up_down_bars {
        let gw = if chart.up_down_gap_width > 0 {
            chart.up_down_gap_width.min(500)
        } else {
            150
        };
        format!(r#"<c:upDownBars><c:gapWidth val="{gw}"/></c:upDownBars>"#)
    } else {
        String::new()
    };
    let cat_crosses_val = match chart.cat_axis_crosses.trim() {
        "min" => "min",
        "max" => "max",
        _ => "autoZero",
    };
    let val_crosses_val = match chart.val_axis_crosses.trim() {
        "min" => "min",
        "max" => "max",
        _ => "autoZero",
    };
    let val_cross_between = match chart.val_axis_cross_between.trim() {
        "midCat" => "midCat",
        _ => "between",
    };
    let disp_units_xml = match chart.display_units.trim() {
        "hundreds" | "thousands" | "tenThousands" | "hundredThousands" | "millions"
        | "tenMillions" | "hundredMillions" | "billions" | "trillions" => {
            format!(
                r#"<c:dispUnits><c:builtInUnit val="{}"/><c:dispUnitsLbl/></c:dispUnits>"#,
                chart.display_units.trim()
            )
        }
        _ => String::new(),
    };
    let sec_val_t_xml = build_axis_title_xml(&chart.secondary_val_axis_title);
    let combo_secondary_xml = if has_combo_secondary {
        let sec_marker = if chart
            .series
            .iter()
            .any(|s| s.secondary_axis && s.chart_type.trim() == "line")
        {
            "0"
        } else {
            "1"
        };
        format!(
            r#"<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>{secondary_series_xml}{dlbls_xml}<c:marker val="{sec_marker}"/><c:smooth val="0"/><c:axId val="1003"/><c:axId val="1004"/></c:lineChart>"#
        )
    } else {
        String::new()
    };
    let combo_sec_axes_xml = if has_combo_secondary {
        format!(
            r#"<c:valAx><c:axId val="1004"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="r"/>{sec_val_t_xml}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="1003"/><c:crosses val="max"/><c:crossBetween val="between"/></c:valAx><c:catAx><c:axId val="1003"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="1004"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>"#
        )
    } else {
        String::new()
    };
    let axes_xml = format!(
        r#"<c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>{cat_t_xml}{tick_marks_xml}<c:tickLblPos val="nextTo"/><c:crossAx val="1002"/><c:crosses val="{cat_crosses_val}"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/></c:catAx><c:valAx><c:axId val="1002"/>{val_scaling_xml}<c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/>{minor_grid_xml}{val_t_xml}{val_numfmt_xml}{tick_marks_xml}<c:tickLblPos val="nextTo"/><c:crossAx val="1001"/><c:crosses val="{val_crosses_val}"/><c:crossBetween val="{val_cross_between}"/>{val_major_unit_xml}{disp_units_xml}</c:valAx>{combo_sec_axes_xml}{dtable_xml}"#
    );
    let scatter_axes_xml = format!(
        r#"<c:valAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>{cat_t_xml}{tick_marks_xml}<c:tickLblPos val="nextTo"/><c:crossAx val="1002"/><c:crosses val="{cat_crosses_val}"/><c:crossBetween val="midCat"/></c:valAx><c:valAx><c:axId val="1002"/>{val_scaling_xml}<c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/>{minor_grid_xml}{val_t_xml}{val_numfmt_xml}{tick_marks_xml}<c:tickLblPos val="nextTo"/><c:crossAx val="1001"/><c:crosses val="{val_crosses_val}"/><c:crossBetween val="midCat"/>{val_major_unit_xml}{disp_units_xml}</c:valAx>"#
    );
    let bar_h_axes_xml = format!(
        r#"<c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>{cat_t_xml}{tick_marks_xml}<c:tickLblPos val="nextTo"/><c:crossAx val="1002"/><c:crosses val="{cat_crosses_val}"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/></c:catAx><c:valAx><c:axId val="1002"/>{val_scaling_xml}<c:delete val="0"/><c:axPos val="b"/><c:majorGridlines/>{minor_grid_xml}{val_t_xml}{val_numfmt_xml}{tick_marks_xml}<c:tickLblPos val="nextTo"/><c:crossAx val="1001"/><c:crosses val="{val_crosses_val}"/><c:crossBetween val="{val_cross_between}"/>{val_major_unit_xml}{disp_units_xml}</c:valAx>{dtable_xml}"#
    );
    let ser_lines_xml = if chart.series_lines {
        "<c:serLines/>"
    } else {
        ""
    };
    let gap_xml = if chart.gap_width > 0 {
        format!(r#"<c:gapWidth val="{}"/>"#, chart.gap_width.min(500))
    } else {
        String::new()
    };
    let overlap_xml_clustered = match chart.overlap {
        Some(ov) => format!(r#"<c:overlap val="{}"/>"#, ov.clamp(-100, 100)),
        None => String::new(),
    };
    let overlap_xml_stacked = match chart.overlap {
        Some(ov) => format!(r#"<c:overlap val="{}"/>"#, ov.clamp(-100, 100)),
        None => r#"<c:overlap val="100"/>"#.to_string(),
    };
    let first_slice_xml = if chart.pie_first_slice_ang > 0 {
        format!(
            r#"<c:firstSliceAng val="{}"/>"#,
            chart.pie_first_slice_ang.min(360)
        )
    } else {
        String::new()
    };
    let hole_size_val = if (10..=90).contains(&chart.doughnut_hole_size) {
        chart.doughnut_hole_size
    } else {
        50
    };
    let plot_body = match ctype {
        "pie" => format!(
            r#"<c:pieChart><c:varyColors val="1"/>{series_xml}{dlbls_xml}{first_slice_xml}</c:pieChart>"#
        ),
        "pie_3d" => format!(
            r#"<c:pie3DChart><c:varyColors val="1"/>{series_xml}{dlbls_xml}</c:pie3DChart>"#
        ),
        "pie_of_pie" | "bar_of_pie" => {
            let opt = if ctype == "bar_of_pie" { "bar" } else { "pie" };
            let gw = if chart.gap_width > 0 {
                chart.gap_width.min(500)
            } else {
                150
            };
            let sz = if (5..=200).contains(&chart.of_pie_second_size) {
                chart.of_pie_second_size
            } else {
                75
            };
            let split_xml = if !chart.of_pie_custom_split_pts.is_empty() {
                let mut pts = String::new();
                for &pt in &chart.of_pie_custom_split_pts {
                    pts.push_str(&format!(r#"<c:secondPiePt val="{pt}"/>"#));
                }
                format!(r#"<c:splitType val="cust"/><c:custSplit>{pts}</c:custSplit>"#)
            } else {
                let st = match chart.of_pie_split_type.trim() {
                    "pos" | "val" | "percent" | "auto" | "cust" => chart.of_pie_split_type.trim(),
                    _ => "pos",
                };
                let sp = if chart.of_pie_split_pos > 0.0 {
                    chart.of_pie_split_pos
                } else {
                    2.0
                };
                let sp_s = if sp.fract().abs() < 1e-9 {
                    format!("{}", sp as i64)
                } else {
                    format!("{sp}")
                };
                format!(r#"<c:splitType val="{st}"/><c:splitPos val="{sp_s}"/>"#)
            };
            format!(
                r#"<c:ofPieChart><c:ofPieType val="{opt}"/><c:varyColors val="1"/>{series_xml}{dlbls_xml}<c:gapWidth val="{gw}"/>{split_xml}<c:secondPieSize val="{sz}"/><c:serLines/></c:ofPieChart>"#
            )
        }
        "doughnut" => format!(
            r#"<c:doughnutChart><c:varyColors val="1"/>{series_xml}{dlbls_xml}{first_slice_xml}<c:holeSize val="{hole_size_val}"/></c:doughnutChart>"#
        ),
        "stock_ohlc" => format!(
            r#"<c:stockChart>{series_xml}{dlbls_xml}<c:hiLowLines/><c:upDownBars><c:gapWidth val="150"/><c:upBars/><c:downBars/></c:upDownBars><c:axId val="1001"/><c:axId val="1002"/></c:stockChart>{axes_xml}"#
        ),
        "stock_hlc" => format!(
            r#"<c:stockChart>{series_xml}{dlbls_xml}<c:hiLowLines/><c:axId val="1001"/><c:axId val="1002"/></c:stockChart>{axes_xml}"#
        ),
        "surface3d" | "surface3d_wireframe" => {
            let wf = if ctype == "surface3d_wireframe" {
                "1"
            } else {
                "0"
            };
            let ser_ax = r#"<c:serAx><c:axId val="1005"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="1002"/><c:crosses val="autoZero"/></c:serAx>"#;
            format!(
                r#"<c:surface3DChart><c:wireframe val="{wf}"/>{series_xml}<c:bandFmts/><c:axId val="1001"/><c:axId val="1002"/><c:axId val="1005"/></c:surface3DChart>{axes_xml}{ser_ax}"#
            )
        }
        "surface" | "surface_wireframe" => {
            let wf = if ctype == "surface_wireframe" {
                "1"
            } else {
                "0"
            };
            let ser_ax = r#"<c:serAx><c:axId val="1005"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="1002"/><c:crosses val="autoZero"/></c:serAx>"#;
            format!(
                r#"<c:surfaceChart><c:wireframe val="{wf}"/>{series_xml}<c:bandFmts/><c:axId val="1001"/><c:axId val="1002"/><c:axId val="1005"/></c:surfaceChart>{axes_xml}{ser_ax}"#
            )
        }
        "line" => format!(
            r#"<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}{drop_lines_xml}{hi_low_xml}{up_down_xml}<c:marker val="0"/><c:axId val="1001"/><c:axId val="1002"/></c:lineChart>{axes_xml}"#
        ),
        "line_markers" => format!(
            r#"<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}{drop_lines_xml}{hi_low_xml}{up_down_xml}<c:marker val="1"/><c:axId val="1001"/><c:axId val="1002"/></c:lineChart>{axes_xml}"#
        ),
        "area" => format!(
            r#"<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}{drop_lines_xml}<c:axId val="1001"/><c:axId val="1002"/></c:areaChart>{axes_xml}"#
        ),
        "area_stacked" => format!(
            r#"<c:areaChart><c:grouping val="stacked"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}{drop_lines_xml}<c:axId val="1001"/><c:axId val="1002"/></c:areaChart>{axes_xml}"#
        ),
        "area_percent" => format!(
            r#"<c:areaChart><c:grouping val="percentStacked"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}{drop_lines_xml}<c:axId val="1001"/><c:axId val="1002"/></c:areaChart>{axes_xml}"#
        ),
        "scatter" => format!(
            r#"<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}<c:axId val="1001"/><c:axId val="1002"/></c:scatterChart>{scatter_axes_xml}"#
        ),
        "bubble" => {
            let b_scale = if chart.bubble_scale > 0 {
                chart.bubble_scale.min(300)
            } else {
                100
            };
            let b_neg = if chart.show_neg_bubbles { "1" } else { "0" };
            let b_rep = if chart.bubble_size_represents.trim() == "w" {
                "w"
            } else {
                "area"
            };
            format!(
                r#"<c:bubbleChart><c:varyColors val="0"/>{series_xml}{dlbls_xml}<c:bubbleScale val="{b_scale}"/><c:showNegBubbles val="{b_neg}"/><c:sizeRepresents val="{b_rep}"/><c:axId val="1001"/><c:axId val="1002"/></c:bubbleChart>{scatter_axes_xml}"#
            )
        }
        "radar" => format!(
            r#"<c:radarChart><c:radarStyle val="marker"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}<c:axId val="1001"/><c:axId val="1002"/></c:radarChart>{axes_xml}"#
        ),
        "bar_stacked" => {
            if chart.view_3d {
                let gap_depth_xml = if chart.gap_depth > 0 {
                    format!(r#"<c:gapDepth val="{}"/>"#, chart.gap_depth.min(500))
                } else {
                    String::new()
                };
                let shape_val = match chart.bar_shape.trim() {
                    "cylinder" | "cone" | "coneToMax" | "pyramid" | "pyramidToMax" | "box" => {
                        chart.bar_shape.trim()
                    }
                    _ => "box",
                };
                format!(
                    r#"<c:bar3DChart><c:barDir val="col"/><c:grouping val="stacked"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}{gap_xml}{gap_depth_xml}<c:shape val="{shape_val}"/><c:axId val="1001"/><c:axId val="1002"/></c:bar3DChart>{axes_xml}"#
                )
            } else {
                format!(
                    r#"<c:barChart><c:barDir val="col"/><c:grouping val="stacked"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}{gap_xml}{overlap_xml_stacked}{ser_lines_xml}<c:axId val="1001"/><c:axId val="1002"/></c:barChart>{axes_xml}"#
                )
            }
        }
        "bar_percent" => {
            if chart.view_3d {
                let gap_depth_xml = if chart.gap_depth > 0 {
                    format!(r#"<c:gapDepth val="{}"/>"#, chart.gap_depth.min(500))
                } else {
                    String::new()
                };
                let shape_val = match chart.bar_shape.trim() {
                    "cylinder" | "cone" | "coneToMax" | "pyramid" | "pyramidToMax" | "box" => {
                        chart.bar_shape.trim()
                    }
                    _ => "box",
                };
                format!(
                    r#"<c:bar3DChart><c:barDir val="col"/><c:grouping val="percentStacked"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}{gap_xml}{gap_depth_xml}<c:shape val="{shape_val}"/><c:axId val="1001"/><c:axId val="1002"/></c:bar3DChart>{axes_xml}"#
                )
            } else {
                format!(
                    r#"<c:barChart><c:barDir val="col"/><c:grouping val="percentStacked"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}{gap_xml}{overlap_xml_stacked}{ser_lines_xml}<c:axId val="1001"/><c:axId val="1002"/></c:barChart>{axes_xml}"#
                )
            }
        }
        "bar_h_stacked" => {
            if chart.view_3d {
                let gap_depth_xml = if chart.gap_depth > 0 {
                    format!(r#"<c:gapDepth val="{}"/>"#, chart.gap_depth.min(500))
                } else {
                    String::new()
                };
                let shape_val = match chart.bar_shape.trim() {
                    "cylinder" | "cone" | "coneToMax" | "pyramid" | "pyramidToMax" | "box" => {
                        chart.bar_shape.trim()
                    }
                    _ => "box",
                };
                format!(
                    r#"<c:bar3DChart><c:barDir val="bar"/><c:grouping val="stacked"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}{gap_xml}{gap_depth_xml}<c:shape val="{shape_val}"/><c:axId val="1001"/><c:axId val="1002"/></c:bar3DChart>{bar_h_axes_xml}"#
                )
            } else {
                format!(
                    r#"<c:barChart><c:barDir val="bar"/><c:grouping val="stacked"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}{gap_xml}{overlap_xml_stacked}{ser_lines_xml}<c:axId val="1001"/><c:axId val="1002"/></c:barChart>{bar_h_axes_xml}"#
                )
            }
        }
        "bar_h_percent" => {
            if chart.view_3d {
                let gap_depth_xml = if chart.gap_depth > 0 {
                    format!(r#"<c:gapDepth val="{}"/>"#, chart.gap_depth.min(500))
                } else {
                    String::new()
                };
                let shape_val = match chart.bar_shape.trim() {
                    "cylinder" | "cone" | "coneToMax" | "pyramid" | "pyramidToMax" | "box" => {
                        chart.bar_shape.trim()
                    }
                    _ => "box",
                };
                format!(
                    r#"<c:bar3DChart><c:barDir val="bar"/><c:grouping val="percentStacked"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}{gap_xml}{gap_depth_xml}<c:shape val="{shape_val}"/><c:axId val="1001"/><c:axId val="1002"/></c:bar3DChart>{bar_h_axes_xml}"#
                )
            } else {
                format!(
                    r#"<c:barChart><c:barDir val="bar"/><c:grouping val="percentStacked"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}{gap_xml}{overlap_xml_stacked}{ser_lines_xml}<c:axId val="1001"/><c:axId val="1002"/></c:barChart>{bar_h_axes_xml}"#
                )
            }
        }
        "bar_h" => {
            if chart.view_3d {
                let gap_depth_xml = if chart.gap_depth > 0 {
                    format!(r#"<c:gapDepth val="{}"/>"#, chart.gap_depth.min(500))
                } else {
                    String::new()
                };
                let shape_val = match chart.bar_shape.trim() {
                    "cylinder" | "cone" | "coneToMax" | "pyramid" | "pyramidToMax" | "box" => {
                        chart.bar_shape.trim()
                    }
                    _ => "box",
                };
                format!(
                    r#"<c:bar3DChart><c:barDir val="bar"/><c:grouping val="clustered"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}{gap_xml}{gap_depth_xml}<c:shape val="{shape_val}"/><c:axId val="1001"/><c:axId val="1002"/></c:bar3DChart>{bar_h_axes_xml}"#
                )
            } else {
                format!(
                    r#"<c:barChart><c:barDir val="bar"/><c:grouping val="clustered"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}{gap_xml}{overlap_xml_clustered}<c:axId val="1001"/><c:axId val="1002"/></c:barChart>{bar_h_axes_xml}"#
                )
            }
        }
        _ => {
            if chart.view_3d {
                let gap_depth_xml = if chart.gap_depth > 0 {
                    format!(r#"<c:gapDepth val="{}"/>"#, chart.gap_depth.min(500))
                } else {
                    String::new()
                };
                let shape_val = match chart.bar_shape.trim() {
                    "cylinder" | "cone" | "coneToMax" | "pyramid" | "pyramidToMax" | "box" => {
                        chart.bar_shape.trim()
                    }
                    _ => "box",
                };
                format!(
                    r#"<c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}{gap_xml}{gap_depth_xml}<c:shape val="{shape_val}"/><c:axId val="1001"/><c:axId val="1002"/></c:bar3DChart>{axes_xml}"#
                )
            } else {
                format!(
                    r#"<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>{series_xml}{dlbls_xml}{gap_xml}{overlap_xml_clustered}<c:axId val="1001"/><c:axId val="1002"/></c:barChart>{combo_secondary_xml}{axes_xml}"#
                )
            }
        }
    };
    let view3d_xml = if matches!(ctype, "surface" | "surface_wireframe") {
        r#"<c:view3D><c:rotX val="90"/><c:rotY val="0"/><c:rAngAx val="0"/><c:perspective val="0"/></c:view3D><c:floor><c:thickness val="0"/></c:floor><c:sideWall><c:thickness val="0"/></c:sideWall><c:backWall><c:thickness val="0"/></c:backWall>"#.to_string()
    } else if matches!(ctype, "surface3d" | "surface3d_wireframe") {
        let rx = if chart.view_3d_rot_x != 0 {
            chart.view_3d_rot_x.clamp(-90, 90)
        } else {
            15
        };
        let ry = if chart.view_3d_rot_y != 0 {
            chart.view_3d_rot_y.clamp(0, 360)
        } else {
            20
        };
        format!(
            r#"<c:view3D><c:rotX val="{rx}"/><c:rotY val="{ry}"/><c:rAngAx val="0"/></c:view3D><c:floor><c:thickness val="0"/></c:floor><c:sideWall><c:thickness val="0"/></c:sideWall><c:backWall><c:thickness val="0"/></c:backWall>"#
        )
    } else if ctype == "pie_3d" {
        let rx = if chart.view_3d_rot_x != 0 {
            chart.view_3d_rot_x.clamp(-90, 90)
        } else {
            30
        };
        let ry = chart.view_3d_rot_y.clamp(0, 360);
        let persp_xml = if chart.view_3d_perspective > 0 {
            format!(
                r#"<c:perspective val="{}"/>"#,
                chart.view_3d_perspective.min(240)
            )
        } else {
            r#"<c:perspective val="30"/>"#.to_string()
        };
        format!(
            r#"<c:view3D><c:rotX val="{rx}"/><c:rotY val="{ry}"/><c:rAngAx val="0"/>{persp_xml}</c:view3D>"#
        )
    } else if chart.view_3d {
        let rx = chart.view_3d_rot_x.clamp(-90, 90);
        let ry = chart.view_3d_rot_y.clamp(0, 360);
        let ra = if chart.view_3d_right_angle_axes {
            "1"
        } else {
            "0"
        };
        let persp_xml = if chart.view_3d_perspective > 0 {
            format!(
                r#"<c:perspective val="{}"/>"#,
                chart.view_3d_perspective.min(240)
            )
        } else {
            String::new()
        };
        format!(
            r#"<c:view3D><c:rotX val="{rx}"/><c:rotY val="{ry}"/><c:rAngAx val="{ra}"/>{persp_xml}</c:view3D><c:floor><c:thickness val="0"/></c:floor><c:sideWall><c:thickness val="0"/></c:sideWall><c:backWall><c:thickness val="0"/></c:backWall>"#
        )
    } else {
        String::new()
    };
    let legend_xml = match chart.legend_pos.trim().to_ascii_lowercase().as_str() {
        "none" => String::new(),
        "t" | "top" => {
            r#"<c:legend><c:legendPos val="t"/><c:overlay val="0"/></c:legend>"#.to_string()
        }
        "l" | "left" => {
            r#"<c:legend><c:legendPos val="l"/><c:overlay val="0"/></c:legend>"#.to_string()
        }
        "r" | "right" => {
            r#"<c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend>"#.to_string()
        }
        _ => r#"<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>"#.to_string(),
    };
    let disp_blanks_xml = match chart.disp_blanks_as.trim() {
        "gap" => r#"<c:dispBlanksAs val="gap"/>"#,
        "zero" => r#"<c:dispBlanksAs val="zero"/>"#,
        "span" => r#"<c:dispBlanksAs val="span"/>"#,
        _ => "",
    };
    let show_dlbls_over_max_xml = if chart.show_dlbls_over_max {
        r#"<c:showDLblsOverMax val="1"/>"#
    } else {
        ""
    };
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:date1904 val="0"/><c:lang val="vi-VN"/><c:roundedCorners val="0"/><c:chart>{title_xml}{view3d_xml}<c:plotArea><c:layout/>{plot_body}</c:plotArea>{legend_xml}<c:plotVisOnly val="1"/>{disp_blanks_xml}{show_dlbls_over_max_xml}</c:chart><c:externalData r:id="rId3"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>"#
    )
}

fn parse_alt_text_from_descr(descr: &str) -> String {
    if !descr.contains("hms:anim=") {
        return descr.trim().to_string();
    }
    let mut parts: Vec<&str> = Vec::new();
    for seg in descr.split(';') {
        let s = seg.trim();
        if !s.is_empty() && !s.starts_with("hms:anim=") {
            parts.push(s);
        }
    }
    parts.join("; ")
}

/// The `val` attribute in thousandths of a percent, as a share of 1.
fn parse_pct(e: &quick_xml::events::BytesStart<'_>) -> f64 {
    let val = parse_attr(e, "val").and_then(|v| v.parse::<f64>().ok());
    val.unwrap_or(0.0) / 100_000.0
}

pub(crate) fn parse_slide_xml(
    xml: &str,
    slide_rels: &HashMap<String, String>,
    charts_by_rid: &HashMap<String, PptChartData>,
) -> Result<PptSlide, String> {
    let mut slide = PptSlide::default();
    let mut r = Reader::from_str(xml);
    let mut in_sp = false;
    let mut in_pic = false;
    let mut in_gf = false;
    let mut in_tbl = false;
    let mut in_timing = false;
    let mut cur_preset_anim = String::new();
    let mut cur_preset_repeat: u32 = 0;
    let mut cur_preset_autorev = false;
    let mut cur_anim_motion_path = String::new();
    let mut cur_anim_color = String::new();
    let mut cur_anim_scale_pct: f64 = 0.0;
    let mut cur_anim_spin_deg: f64 = 0.0;
    let mut in_anim_scale = false;
    let mut in_anim_clr = false;
    let mut in_anim_clr_to = false;
    let mut cur_anim_spid = String::new();
    let mut cur_spid = String::new();
    let mut el_spids: Vec<String> = Vec::new();
    let mut timing_anims: HashMap<String, ParsedTimingAnim> = HashMap::new();
    let mut in_media_node = false;
    let mut cur_media_vol: u32 = 80;
    let mut audio_media_vols: HashMap<String, u32> = HashMap::new();
    let mut audio_auto_spids: HashMap<String, bool> = HashMap::new();
    let mut in_main_seq = false;
    let mut in_interactive_seq = false;
    let mut in_play_cmd = false;
    let mut in_prst_shdw = false;
    let mut cur_el = PptElement::default();
    let mut in_sp_pr = false;
    let mut in_ln = false;
    let mut in_blip = false;
    let mut in_clr_change = false;
    let mut in_clr_from = false;
    let mut in_clr_to = false;
    let mut clr_change_from = String::new();
    let mut clr_change_to = String::new();
    let mut clr_change_to_alpha_zero = false;
    let mut in_duotone = false;
    let mut duotone_colors: Vec<String> = Vec::new();
    let mut in_scene3d = false;
    let mut in_mc_fallback = false;
    let mut in_bu_clr = false;
    let mut in_bu_blip = false;
    let mut in_av_lst = false;
    let mut in_effect_lst = false;
    let mut in_glow = false;
    let mut in_rpr = false;
    let mut in_rpr_ln = false;
    let mut in_rpr_effect_lst = false;
    let mut in_rpr_glow = false;
    let mut in_rpr_highlight = false;
    let mut in_tab_lst = false;
    let mut in_cust_dash = false;
    let mut in_tbl_style_id = false;
    let mut in_cust_geom = false;
    let mut cust_path_w: f64 = 1.0;
    let mut cust_path_h: f64 = 1.0;
    let mut cust_cmd_op = String::new();
    let mut cust_cmd_pts: Vec<[f64; 2]> = Vec::new();
    let mut in_sp_grad_fill = false;
    let mut sp_grad_stops: Vec<(u32, String)> = Vec::new();
    let mut cur_sp_gs_pos: u32 = 0;
    let mut in_extrusion_clr = false;
    let mut in_contour_clr = false;
    let mut in_sp_patt_fill = false;
    let mut in_sp_patt_fg = false;
    let mut in_sp_patt_bg = false;
    let mut in_sp_blip_fill = false;
    let mut in_bg = false;
    let mut in_grad_fill = false;
    let mut in_patt_fill = false;
    let mut in_patt_fg = false;
    let mut in_patt_bg = false;
    let mut grad_stops: Vec<String> = Vec::new();
    let mut in_cnv_pr = false;
    let mut in_ln_spc = false;
    let mut in_spc_bef = false;
    let (mut spc_bef_pct, mut spc_aft_pct) = (0.0, 0.0);
    let mut in_spc_aft = false;
    let mut in_t = false;
    let mut para_lines: Vec<String> = Vec::new();
    let mut cur_line = String::new();
    let mut cur_p_bullet = false;
    let mut cur_p_numbered = false;
    let mut cur_ph_type = String::new();
    let mut cur_tbl_rows: Vec<Vec<String>> = Vec::new();
    let mut cur_tbl_row: Vec<String> = Vec::new();
    let mut in_tc = false;
    let mut in_tc_pr = false;
    let mut in_tc_ln = false;
    let mut tc_diag_mode: u8 = 0;
    let mut tc_diag_down = String::new();
    let mut tc_diag_up = String::new();
    let mut tc_diag_w_pt: f64 = 0.0;
    let mut in_tc_rpr = false;
    let mut tc_text = String::new();
    let mut tc_size_pt = 0.0;
    let mut tc_covered = false;
    let mut is_text_box = false;
    let mut tc_fill = String::new();
    let mut tc_text_color = String::new();
    let mut tc_bold: Option<bool> = None;
    let mut tc_align = String::new();
    let mut seq = 1usize;

    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                match tag {
                    "p:sld" => {
                        if parse_attr(e, "show").as_deref() == Some("0") {
                            slide.hidden = true;
                        }
                        if parse_attr(e, "showMasterSp").as_deref() == Some("0") {
                            slide.hide_master_shapes = true;
                        }
                    }
                    "p:bg" => {
                        in_bg = true;
                        slide.bg_image_name = parse_attr(e, "hmsImage").unwrap_or_default();
                        in_grad_fill = false;
                        in_patt_fill = false;
                        in_patt_fg = false;
                        in_patt_bg = false;
                        grad_stops.clear();
                    }
                    "a:gradFill" if in_bg => {
                        in_grad_fill = true;
                        grad_stops.clear();
                    }
                    "a:pattFill" if in_bg => {
                        in_patt_fill = true;
                        in_patt_fg = false;
                        in_patt_bg = false;
                        if let Some(prst) = parse_attr(e, "prst") {
                            slide.bg_pattern = prst;
                        }
                    }
                    "a:fgClr" if in_bg && in_patt_fill => {
                        in_patt_fg = true;
                    }
                    "a:bgClr" if in_bg && in_patt_fill => {
                        in_patt_bg = true;
                    }
                    "a:gradFill" if in_sp_pr && !in_ln => {
                        in_sp_grad_fill = true;
                        sp_grad_stops.clear();
                        cur_sp_gs_pos = 0;
                    }
                    "a:gs" if in_sp_pr && in_sp_grad_fill => {
                        cur_sp_gs_pos = parse_attr(e, "pos")
                            .and_then(|s| s.parse::<u32>().ok())
                            .unwrap_or(0);
                    }
                    "a:path" if in_sp_pr && in_sp_grad_fill => {
                        if let Some(pt) = parse_attr(e, "path") {
                            if matches!(pt.as_str(), "circle" | "rect" | "shape") {
                                cur_el.fill_gradient_type = pt;
                            }
                        }
                    }
                    "a:extrusionClr" if in_sp_pr => in_extrusion_clr = true,
                    "a:contourClr" if in_sp_pr => in_contour_clr = true,
                    "a:pattFill" if in_sp_pr && !in_ln => {
                        in_sp_patt_fill = true;
                        in_sp_patt_fg = false;
                        in_sp_patt_bg = false;
                        if let Some(prst) = parse_attr(e, "prst") {
                            cur_el.fill_pattern = prst;
                        }
                    }
                    "a:blipFill" if in_sp_pr && !in_ln && in_sp => {
                        in_sp_blip_fill = true;
                    }
                    "a:tile" if in_sp_blip_fill => {
                        cur_el.fill_image_tile = true;
                    }
                    "a:fgClr" if in_sp_pr && in_sp_patt_fill => {
                        in_sp_patt_fg = true;
                    }
                    "a:bgClr" if in_sp_pr && in_sp_patt_fill => {
                        in_sp_patt_bg = true;
                    }
                    "p:sp" | "p:cxnSp" => {
                        in_sp = true;
                        is_text_box = false;
                        cur_spid.clear();
                        cur_ph_type.clear();
                        cur_p_bullet = false;
                        cur_p_numbered = false;
                        cur_el = PptElement {
                            id: format!("el{seq}"),
                            kind: if tag == "p:cxnSp" {
                                "line".into()
                            } else {
                                "textbox".into()
                            },
                            ..Default::default()
                        };
                        seq += 1;
                        para_lines.clear();
                        cur_line.clear();
                    }
                    "p:pic" => {
                        in_pic = true;
                        cur_spid.clear();
                        cur_el = PptElement {
                            id: format!("img{seq}"),
                            kind: "image".into(),
                            ..Default::default()
                        };
                        seq += 1;
                    }
                    "p:graphicFrame" => {
                        in_gf = true;
                        cur_spid.clear();
                        cur_el = PptElement {
                            id: format!("tbl{seq}"),
                            kind: "table".into(),
                            ..Default::default()
                        };
                        seq += 1;
                    }
                    "a:tbl" => {
                        in_tbl = true;
                        cur_tbl_rows.clear();
                        cur_el.kind = "table".into();
                        if !in_gf {
                            cur_el.id = format!("tbl{seq}");
                            seq += 1;
                        }
                    }
                    "a:tblPr" if in_tbl => {
                        if parse_attr(e, "lastRow").as_deref() == Some("1") {
                            cur_el.table_last_row = true;
                        }
                        if parse_attr(e, "firstCol").as_deref() == Some("1") {
                            cur_el.table_first_col = true;
                        }
                        if parse_attr(e, "lastCol").as_deref() == Some("1") {
                            cur_el.table_last_col = true;
                        }
                        if parse_attr(e, "bandCol").as_deref() == Some("1") {
                            cur_el.table_band_col = true;
                        }
                    }
                    "a:tableStyleId" if in_tbl => {
                        in_tbl_style_id = true;
                        cur_el.table_style_id.clear();
                    }
                    "p:timing" => {
                        in_timing = true;
                        cur_preset_anim.clear();
                        cur_preset_repeat = 0;
                        cur_preset_autorev = false;
                        cur_anim_motion_path.clear();
                        cur_anim_color.clear();
                        cur_anim_scale_pct = 0.0;
                        cur_anim_spin_deg = 0.0;
                        cur_anim_spid.clear();
                    }
                    "p:cTn" if in_timing => {
                        match parse_attr(e, "nodeType").as_deref() {
                            Some("mainSeq") => {
                                in_main_seq = true;
                                in_interactive_seq = false;
                            }
                            Some("interactiveSeq") => {
                                in_interactive_seq = true;
                                in_main_seq = false;
                            }
                            _ => {}
                        }
                        let pcls = parse_attr(e, "presetClass").unwrap_or_default();
                        if matches!(pcls.as_str(), "entr" | "emph" | "path") {
                            if let Some(pid) = parse_attr(e, "presetID") {
                                cur_preset_anim = match (pcls.as_str(), pid.as_str()) {
                                    ("path", _) => "motion".to_string(),
                                    ("emph", "8") => "spin".to_string(),
                                    ("emph", "6") => "grow_shrink".to_string(),
                                    ("emph", "7") => "fill_color".to_string(),
                                    _ => preset_id_to_anim(&pid).to_string(),
                                };
                                cur_preset_repeat = parse_attr(e, "repeatCount")
                                    .and_then(|s| s.parse::<u32>().ok())
                                    .map(|v| (v / 1000).max(if v > 0 { 1 } else { 0 }))
                                    .unwrap_or(0);
                                cur_preset_autorev =
                                    parse_attr(e, "autoRev").as_deref() == Some("1");
                                cur_anim_motion_path.clear();
                                cur_anim_color.clear();
                                cur_anim_scale_pct = 0.0;
                                cur_anim_spin_deg = 0.0;
                                cur_anim_spid.clear();
                            }
                        }
                    }
                    "p:animMotion" if in_timing => {
                        cur_preset_anim = "motion".to_string();
                        if let Some(mp) = parse_attr(e, "path") {
                            cur_anim_motion_path = mp;
                        }
                    }
                    "p:animRot" if in_timing => {
                        cur_preset_anim = "spin".to_string();
                        if let Some(by) = parse_attr(e, "by").and_then(|s| s.parse::<f64>().ok()) {
                            cur_anim_spin_deg = (by / 60000.0 * 100.0).round() / 100.0;
                        }
                    }
                    "p:animScale" if in_timing => {
                        cur_preset_anim = "grow_shrink".to_string();
                        in_anim_scale = true;
                    }
                    "p:animClr" if in_timing => {
                        cur_preset_anim = "fill_color".to_string();
                        in_anim_clr = true;
                    }
                    "p:to" if in_anim_clr => in_anim_clr_to = true,
                    "p:by" if in_anim_scale => {
                        if let Some(xv) = parse_attr(e, "x").and_then(|s| s.parse::<f64>().ok()) {
                            cur_anim_scale_pct = (xv / 1000.0 * 100.0).round() / 100.0;
                            if !cur_anim_spid.is_empty() {
                                if let Some(ent) = timing_anims.get_mut(&cur_anim_spid) {
                                    ent.scale_pct = cur_anim_scale_pct;
                                }
                            }
                        }
                    }
                    "p:cmd" if in_timing => {
                        if parse_attr(e, "cmd")
                            .map(|c| c.starts_with("playFrom"))
                            .unwrap_or(false)
                        {
                            in_play_cmd = true;
                        }
                    }
                    "p:cMediaNode" if in_timing => {
                        in_media_node = true;
                        cur_media_vol = parse_attr(e, "vol")
                            .and_then(|s| s.parse::<u32>().ok())
                            .map(|v| (v / 1000).min(100))
                            .unwrap_or(80);
                    }
                    "p:spTgt" if in_timing => {
                        if let Some(sid) = parse_attr(e, "spid") {
                            if in_media_node {
                                audio_media_vols.insert(sid, cur_media_vol);
                            } else if in_play_cmd && in_main_seq && !in_interactive_seq {
                                audio_auto_spids.insert(sid, true);
                            } else if !cur_preset_anim.is_empty() {
                                cur_anim_spid = sid.clone();
                                timing_anims.entry(sid).or_insert_with(|| ParsedTimingAnim {
                                    anim: cur_preset_anim.clone(),
                                    repeat: cur_preset_repeat,
                                    autorev: cur_preset_autorev,
                                    motion_path: cur_anim_motion_path.clone(),
                                    color: cur_anim_color.clone(),
                                    scale_pct: cur_anim_scale_pct,
                                    spin_deg: cur_anim_spin_deg,
                                });
                            }
                        }
                    }
                    "a:audioFile" if in_pic => {
                        cur_el.kind = "audio".into();
                        if let Some(rid) = parse_attr(e, "link") {
                            if let Some(tgt) = slide_rels.get(&rid) {
                                if let Some(fname) =
                                    Path::new(tgt).file_name().and_then(|s| s.to_str())
                                {
                                    cur_el.audio_name = fname.to_string();
                                }
                            }
                        }
                    }
                    "p14:media" if in_pic => {
                        if let Some(rid) = parse_attr(e, "embed") {
                            if let Some(tgt) = slide_rels.get(&rid) {
                                if let Some(fname) =
                                    Path::new(tgt).file_name().and_then(|s| s.to_str())
                                {
                                    cur_el.kind = "audio".into();
                                    cur_el.audio_name = fname.to_string();
                                }
                            }
                        }
                    }
                    "p:cNvPr" if in_sp || in_pic || in_gf => {
                        in_cnv_pr = true;
                        if let Some(sid) = parse_attr(e, "id") {
                            cur_spid = sid;
                        }
                        cur_el.name = parse_attr(e, "name").unwrap_or_default();
                        cur_el.source_text = parse_attr(e, "hmsText").unwrap_or_default();
                        cur_el.paint =
                            parse_attr(e, "hmsFill").and_then(|v| serde_json::from_str(&v).ok());
                        cur_el.connector = parse_attr(e, "hmsConnector").unwrap_or_default();
                        cur_el.source_shape = parse_attr(e, "hmsShape").unwrap_or_default();
                        cur_el.object_index =
                            parse_attr(e, "hmsObject").and_then(|v| v.parse().ok());
                        cur_el.groups = parse_attr(e, "hmsGroup")
                            .map_or_else(Vec::new, |v| ppt_inherit::groups(&v));
                        if parse_attr(e, "hidden").as_deref() == Some("1") {
                            cur_el.hidden = true;
                        }
                        if let Some(d) = parse_attr(e, "descr") {
                            let anim = parse_hms_anim_from_descr(&d);
                            if !anim.is_empty() {
                                cur_el.animation = anim;
                            }
                            let alt = parse_alt_text_from_descr(&d);
                            if !alt.is_empty() {
                                cur_el.alt_text = alt;
                            }
                        }
                    }
                    "a:hlinkClick" if in_cnv_pr => {
                        if let Some(tip) = parse_attr(e, "tooltip") {
                            if !tip.trim().is_empty() {
                                cur_el.click_tooltip = tip;
                            }
                        }
                        if let Some(act) = parse_attr(e, "action") {
                            if let Some(j) = act.split("jump=").nth(1) {
                                cur_el.click_action = j.trim().to_string();
                            }
                        }
                        if let Some(rid) = parse_attr(e, "id") {
                            if !rid.is_empty() {
                                if let Some(url) = slide_rels.get(&rid) {
                                    cur_el.hyperlink = normalize_parsed_slide_hyperlink(url);
                                }
                            }
                        }
                    }
                    "a:hlinkHover" if in_cnv_pr => {
                        if let Some(tip) = parse_attr(e, "tooltip") {
                            if !tip.trim().is_empty() {
                                cur_el.hover_tooltip = tip;
                            }
                        }
                        if let Some(act) = parse_attr(e, "action") {
                            if let Some(j) = act.split("jump=").nth(1) {
                                cur_el.hover_action = j.trim().to_string();
                            } else if act.contains("hlinksldjump") {
                                if let Some(rid) = parse_attr(e, "id") {
                                    if let Some(url) = slide_rels.get(&rid) {
                                        cur_el.hover_action = normalize_parsed_slide_hyperlink(url);
                                    }
                                }
                            }
                        } else if let Some(rid) = parse_attr(e, "id") {
                            if !rid.is_empty() {
                                if let Some(url) = slide_rels.get(&rid) {
                                    cur_el.hover_action = normalize_parsed_slide_hyperlink(url);
                                }
                            }
                        }
                    }
                    "a:xfrm" | "p:xfrm" if in_sp || in_pic || in_gf => {
                        if let Some(rot) = parse_attr(e, "rot").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.rotation_deg = (rot / 60000.0 * 10.0).round() / 10.0;
                        }
                        if parse_attr(e, "flipH").as_deref() == Some("1") {
                            cur_el.flip_h = true;
                        }
                        if parse_attr(e, "flipV").as_deref() == Some("1") {
                            cur_el.flip_v = true;
                        }
                    }
                    "a:tr" if in_tbl => cur_tbl_row = Vec::new(),
                    "a:gridCol" if in_tbl => {
                        if let Some(w) = parse_attr(e, "w").and_then(|v| v.parse::<f64>().ok()) {
                            cur_el.table_col_widths_pt.push(w / EMU_PER_PT);
                        }
                    }
                    "a:tc" if in_tbl => {
                        in_tc = true;
                        in_tc_pr = false;
                        in_tc_ln = false;
                        tc_diag_mode = 0;
                        tc_diag_down.clear();
                        tc_diag_up.clear();
                        tc_diag_w_pt = 0.0;
                        in_tc_rpr = false;
                        tc_text.clear();
                        tc_size_pt = 0.0;
                        tc_covered = parse_attr(e, "hMerge")
                            .or(parse_attr(e, "vMerge"))
                            .is_some();
                        tc_fill.clear();
                        tc_text_color.clear();
                        tc_bold = None;
                        tc_align.clear();
                        let gspan = parse_attr(e, "gridSpan")
                            .and_then(|s| s.parse::<usize>().ok())
                            .unwrap_or(1);
                        let rspan = parse_attr(e, "rowSpan")
                            .and_then(|s| s.parse::<usize>().ok())
                            .unwrap_or(1);
                        if gspan > 1 || rspan > 1 {
                            cur_el.table_merges.push(PptTableMerge {
                                row: cur_tbl_rows.len(),
                                col: cur_tbl_row.len(),
                                row_span: rspan.max(1),
                                col_span: gspan.max(1),
                            });
                        }
                    }
                    "a:tcPr" if in_tc => {
                        in_tc_pr = true;
                        in_tc_ln = false;
                        tc_diag_mode = 0;
                    }
                    "a:lnL" | "a:lnR" | "a:lnT" | "a:lnB" if in_tc_pr => {
                        in_tc_ln = true;
                        tc_diag_mode = 0;
                    }
                    "a:lnTlToBr" if in_tc_pr => {
                        in_tc_ln = true;
                        tc_diag_mode = 1;
                        if let Some(w) = parse_attr(e, "w").and_then(|v| v.parse::<f64>().ok()) {
                            if w > 0.0 {
                                tc_diag_w_pt = (w / EMU_PER_PT * 100.0).round() / 100.0;
                            }
                        }
                    }
                    "a:lnBlToTr" if in_tc_pr => {
                        in_tc_ln = true;
                        tc_diag_mode = 2;
                        if let Some(w) = parse_attr(e, "w").and_then(|v| v.parse::<f64>().ok()) {
                            if w > 0.0 {
                                tc_diag_w_pt = (w / EMU_PER_PT * 100.0).round() / 100.0;
                            }
                        }
                    }
                    "a:rPr" if in_tc => {
                        in_tc_rpr = true;
                        if let Some(bv) = parse_attr(e, "b") {
                            tc_bold = Some(bv == "1" || bv.eq_ignore_ascii_case("true"));
                        }
                        if let Some(v) = parse_attr(e, "sz").and_then(|v| v.parse::<f64>().ok()) {
                            tc_size_pt = v / 100.0;
                        }
                    }
                    "a:pPr" if in_tc => {
                        if let Some(al) = parse_attr(e, "algn") {
                            tc_align = match al.as_str() {
                                "ctr" => "center".into(),
                                "r" => "right".into(),
                                "l" => "left".into(),
                                _ => String::new(),
                            };
                        }
                    }
                    "p:spPr" => in_sp_pr = true,
                    "a:ln" if in_rpr => {
                        in_rpr_ln = true;
                        if let Some(w) = parse_attr(e, "w").and_then(|v| v.parse::<f64>().ok()) {
                            if w > 0.0 {
                                cur_el.text_outline_pt = (w / EMU_PER_PT * 100.0).round() / 100.0;
                            }
                        }
                    }
                    "a:ln" if in_sp_pr => {
                        in_ln = true;
                        if let Some(w) = parse_attr(e, "w").and_then(|v| v.parse::<f64>().ok()) {
                            if w > 0.0 {
                                cur_el.stroke_pt = (w / EMU_PER_PT * 100.0).round() / 100.0;
                            }
                        }
                        if let Some(cmpd) = parse_attr(e, "cmpd") {
                            if matches!(
                                cmpd.as_str(),
                                "sng" | "dbl" | "thickThin" | "thinThick" | "tri"
                            ) {
                                cur_el.stroke_compound = cmpd;
                            }
                        }
                        if let Some(cap) = parse_attr(e, "cap") {
                            if matches!(cap.as_str(), "flat" | "rnd" | "sq") {
                                cur_el.stroke_cap = cap;
                            }
                        }
                    }
                    "a:blip" if in_bu_blip => {
                        if let Some(rid) = parse_attr(e, "embed") {
                            if let Some(target) = slide_rels.get(&rid) {
                                let fname = Path::new(target)
                                    .file_name()
                                    .and_then(|n| n.to_str())
                                    .unwrap_or("image.png")
                                    .to_string();
                                cur_el.bullet_image_name = fname;
                            }
                        }
                    }
                    "a:blip" if in_sp_blip_fill => {
                        if let Some(rid) = parse_attr(e, "embed") {
                            if let Some(target) = slide_rels.get(&rid) {
                                let fname = Path::new(target)
                                    .file_name()
                                    .and_then(|n| n.to_str())
                                    .unwrap_or("image.png")
                                    .to_string();
                                cur_el.fill_image_name = fname;
                            }
                        }
                    }
                    "a:blip" if in_pic => {
                        in_blip = true;
                        if let Some(rid) = parse_attr(e, "embed") {
                            if let Some(target) = slide_rels.get(&rid) {
                                let fname = Path::new(target)
                                    .file_name()
                                    .and_then(|n| n.to_str())
                                    .unwrap_or("image.png")
                                    .to_string();
                                cur_el.image_name = fname;
                            }
                        }
                    }
                    "a:grayscl" if in_blip => cur_el.img_grayscale = true,
                    "a:alphaModFix" if in_blip => {
                        if let Some(amt) = parse_attr(e, "amt").and_then(|v| v.parse::<f64>().ok())
                        {
                            let pct = (amt / 1000.0 * 100.0).round() / 100.0;
                            if pct > 0.0 && pct < 100.0 {
                                cur_el.img_alpha_pct = pct;
                            }
                        }
                    }
                    "a:alpha" if in_blip && in_clr_change && in_clr_to => {
                        if parse_attr(e, "val").as_deref() == Some("0") {
                            clr_change_to_alpha_zero = true;
                        }
                    }
                    "a:clrChange" if in_blip => {
                        in_clr_change = true;
                        in_clr_from = false;
                        in_clr_to = false;
                        clr_change_from.clear();
                        clr_change_to.clear();
                        clr_change_to_alpha_zero = false;
                    }
                    "a:clrFrom" if in_blip && in_clr_change => {
                        in_clr_from = true;
                    }
                    "a:clrTo" if in_blip && in_clr_change => {
                        in_clr_to = true;
                    }
                    "a:duotone" if in_blip => {
                        in_duotone = true;
                        duotone_colors.clear();
                    }
                    "a:blur" if in_blip => {
                        if let Some(rad) = parse_attr(e, "rad").and_then(|v| v.parse::<f64>().ok())
                        {
                            if rad > 0.0 {
                                cur_el.img_blur_pt = (rad / EMU_PER_PT * 10.0).round() / 10.0;
                            }
                        }
                    }
                    "mc:Fallback" => in_mc_fallback = true,
                    "a:scene3d" if in_sp_pr => in_scene3d = true,
                    "a:camera" if in_sp_pr && in_scene3d => {
                        if let Some(prst) = parse_attr(e, "prst") {
                            if !prst.trim().is_empty() {
                                cur_el.camera_preset = prst.trim().to_string();
                            }
                        }
                    }
                    "a:rot" if in_sp_pr && in_scene3d => {
                        if let Some(v) = parse_attr(e, "lat").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.camera_rot_lat_deg = (v / 60000.0 * 100.0).round() / 100.0;
                        }
                        if let Some(v) = parse_attr(e, "lon").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.camera_rot_lon_deg = (v / 60000.0 * 100.0).round() / 100.0;
                        }
                        if let Some(v) = parse_attr(e, "rev").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.camera_rot_rev_deg = (v / 60000.0 * 100.0).round() / 100.0;
                        }
                    }
                    "a:lightRig" if in_sp_pr && in_scene3d => {
                        if let Some(rig) = parse_attr(e, "rig") {
                            if !rig.trim().is_empty() {
                                cur_el.light_rig = rig.trim().to_string();
                            }
                        }
                        if let Some(dir) = parse_attr(e, "dir") {
                            if !dir.trim().is_empty() {
                                cur_el.light_dir = dir.trim().to_string();
                            }
                        }
                    }
                    "a:round" if in_ln => cur_el.stroke_join = "round".into(),
                    "a:bevel" if in_ln => cur_el.stroke_join = "bevel".into(),
                    "a:miter" if in_ln => cur_el.stroke_join = "miter".into(),
                    "a:biLevel" if in_blip => {
                        if let Some(t) = parse_attr(e, "thresh").and_then(|v| v.parse::<f64>().ok())
                        {
                            let pct = (t / 1000.0).round() as u32;
                            if (1..=100).contains(&pct) {
                                cur_el.img_bilevel_thresh = pct;
                            }
                        }
                    }
                    "a:lum" if in_blip => {
                        if let Some(b) = parse_attr(e, "bright").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.img_brightness_pct =
                                (b / 1000.0).round().clamp(-100.0, 100.0) as i32;
                        }
                        if let Some(c) =
                            parse_attr(e, "contrast").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.img_contrast_pct =
                                (c / 1000.0).round().clamp(-100.0, 100.0) as i32;
                        }
                    }
                    "a:buClr" if in_sp => in_bu_clr = true,
                    "a:buSzPct" if in_sp => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                            let pct = (v / 1000.0).round() as u32;
                            if (25..=400).contains(&pct) {
                                cur_el.bullet_size_pct = pct;
                            }
                        }
                    }
                    "a:buSzPts" if in_sp => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                            if v > 0.0 {
                                cur_el.bullet_size_pt = (v / 100.0 * 100.0).round() / 100.0;
                            }
                        }
                    }
                    "a:custDash" if in_ln => in_cust_dash = true,
                    "a:ds" if in_ln && in_cust_dash => {
                        if let (Some(d), Some(sp)) = (
                            parse_attr(e, "d").and_then(|v| v.parse::<u32>().ok()),
                            parse_attr(e, "sp").and_then(|v| v.parse::<u32>().ok()),
                        ) {
                            cur_el.stroke_custom_dash.push((d / 1000, sp / 1000));
                        }
                    }
                    "a:effectLst" if in_sp_pr => in_effect_lst = true,
                    "a:effectLst" if in_rpr => in_rpr_effect_lst = true,
                    "a:highlight" if in_rpr => in_rpr_highlight = true,
                    "a:tabLst" if in_sp => in_tab_lst = true,
                    "a:tab" if in_sp && in_tab_lst => {
                        if let Some(pos) = parse_attr(e, "pos").and_then(|v| v.parse::<f64>().ok())
                        {
                            let pos_pt = (pos / EMU_PER_PT * 100.0).round() / 100.0;
                            let align = match parse_attr(e, "algn").as_deref() {
                                Some("ctr") => "ctr",
                                Some("r") => "r",
                                Some("dec") => "dec",
                                _ => "l",
                            }
                            .to_string();
                            if !cur_el
                                .tab_stops
                                .iter()
                                .any(|t| (t.pos_pt - pos_pt).abs() < 0.05 && t.align == align)
                            {
                                cur_el.tab_stops.push(PptTabStop { pos_pt, align });
                            }
                        }
                    }
                    "a:outerShdw" if in_sp_pr => cur_el.shadow = true,
                    "a:innerShdw" if in_sp_pr => cur_el.inner_shadow = true,
                    "a:prstShdw" if in_sp_pr => {
                        in_prst_shdw = true;
                        if let Some(prst) = parse_attr(e, "prst") {
                            if !prst.trim().is_empty() {
                                cur_el.preset_shadow = prst.trim().to_string();
                            }
                        }
                    }
                    "a:outerShdw" if in_rpr => cur_el.text_shadow = true,
                    "a:glow" if in_rpr => {
                        in_rpr_glow = true;
                        if let Some(rad) = parse_attr(e, "rad").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.text_glow_radius_pt = (rad / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                    }
                    "a:glow" if in_sp_pr => {
                        in_glow = true;
                        if let Some(rad) = parse_attr(e, "rad").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.glow_radius_pt = (rad / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                    }
                    "a:reflection" if in_sp_pr => cur_el.reflection = true,
                    "a:softEdge" if in_sp_pr => {
                        if let Some(rad) = parse_attr(e, "rad").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.soft_edge_pt = (rad / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                    }
                    "a:sp3d" if in_sp_pr => {
                        if let Some(eh) =
                            parse_attr(e, "extrusionH").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.extrusion_pt = (eh / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                        if let Some(cw) =
                            parse_attr(e, "contourW").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.contour_pt = (cw / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                        if let Some(mat) = parse_attr(e, "prstMaterial") {
                            if !mat.trim().is_empty() {
                                cur_el.material_preset = mat.trim().to_string();
                            }
                        }
                    }
                    "a:bevelT" if in_sp_pr => {
                        cur_el.bevel_preset =
                            parse_attr(e, "prst").unwrap_or_else(|| "circle".to_string());
                        if let Some(w) = parse_attr(e, "w").and_then(|v| v.parse::<f64>().ok()) {
                            cur_el.bevel_width_pt = (w / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                        if let Some(h) = parse_attr(e, "h").and_then(|v| v.parse::<f64>().ok()) {
                            cur_el.bevel_height_pt = (h / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                    }
                    "a:bevelB" if in_sp_pr => {
                        cur_el.bevel_bottom_preset =
                            parse_attr(e, "prst").unwrap_or_else(|| "circle".to_string());
                        if let Some(w) = parse_attr(e, "w").and_then(|v| v.parse::<f64>().ok()) {
                            cur_el.bevel_bottom_width_pt = (w / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                        if let Some(h) = parse_attr(e, "h").and_then(|v| v.parse::<f64>().ok()) {
                            cur_el.bevel_bottom_height_pt = (h / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                    }
                    "a:noAutofit" if in_sp => cur_el.text_autofit = "none".into(),
                    "a:normAutofit" if in_sp => {
                        cur_el.text_autofit = "shrink".into();
                        if let Some(fs) =
                            parse_attr(e, "fontScale").and_then(|v| v.parse::<f64>().ok())
                        {
                            if fs > 0.0 {
                                cur_el.autofit_font_scale_pct =
                                    (fs / 1000.0 * 100.0).round() / 100.0;
                            }
                        }
                        if let Some(lr) =
                            parse_attr(e, "lnSpcReduction").and_then(|v| v.parse::<f64>().ok())
                        {
                            if lr > 0.0 {
                                cur_el.autofit_ln_spc_reduction_pct =
                                    (lr / 1000.0 * 100.0).round() / 100.0;
                            }
                        }
                    }
                    "a:spAutoFit" if in_sp => cur_el.text_autofit = "resize".into(),
                    "a:prstTxWarp" if in_sp => {
                        if let Some(prst) = parse_attr(e, "prst") {
                            if !prst.is_empty() && prst != "textNoShape" {
                                cur_el.text_warp = prst;
                            }
                        }
                    }
                    "a:spLocks" if in_sp => {
                        if parse_attr(e, "noChangeAspect").as_deref() == Some("1") {
                            cur_el.lock_aspect_ratio = true;
                        }
                    }
                    "a:picLocks" if in_pic => {
                        if parse_attr(e, "noChangeAspect").as_deref() == Some("1") {
                            cur_el.lock_aspect_ratio = true;
                        }
                    }
                    "a:srcRect" if in_pic => {
                        if let Some(v) = parse_attr(e, "l").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.crop_left = ((v / 100000.0).clamp(0.0, 0.49) * 1_000_000.0)
                                .round()
                                / 1_000_000.0;
                        }
                        if let Some(v) = parse_attr(e, "t").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.crop_top = ((v / 100000.0).clamp(0.0, 0.49) * 1_000_000.0)
                                .round()
                                / 1_000_000.0;
                        }
                        if let Some(v) = parse_attr(e, "r").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.crop_right = ((v / 100000.0).clamp(0.0, 0.49) * 1_000_000.0)
                                .round()
                                / 1_000_000.0;
                        }
                        if let Some(v) = parse_attr(e, "b").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.crop_bottom = ((v / 100000.0).clamp(0.0, 0.49) * 1_000_000.0)
                                .round()
                                / 1_000_000.0;
                        }
                    }
                    "a:headEnd" if in_ln => {
                        if let Some(t) = parse_attr(e, "type") {
                            if !t.is_empty() && t != "none" {
                                cur_el.start_arrow = true;
                                if t != "triangle" {
                                    cur_el.start_arrow_type = t;
                                }
                            }
                        }
                        if let Some(w) = parse_attr(e, "w") {
                            if matches!(w.as_str(), "sm" | "med" | "lg") {
                                cur_el.start_arrow_w = w;
                            }
                        }
                        if let Some(l) = parse_attr(e, "len") {
                            if matches!(l.as_str(), "sm" | "med" | "lg") {
                                cur_el.start_arrow_len = l;
                            }
                        }
                    }
                    "a:tailEnd" if in_ln => {
                        if let Some(t) = parse_attr(e, "type") {
                            if !t.is_empty() && t != "none" {
                                cur_el.end_arrow = true;
                                if t != "triangle" {
                                    cur_el.end_arrow_type = t;
                                }
                            }
                        }
                        if let Some(w) = parse_attr(e, "w") {
                            if matches!(w.as_str(), "sm" | "med" | "lg") {
                                cur_el.end_arrow_w = w;
                            }
                        }
                        if let Some(l) = parse_attr(e, "len") {
                            if matches!(l.as_str(), "sm" | "med" | "lg") {
                                cur_el.end_arrow_len = l;
                            }
                        }
                    }
                    "a:avLst" if in_sp_pr => in_av_lst = true,
                    "a:gd" if in_av_lst => {
                        if parse_attr(e, "name").as_deref() == Some("adj") {
                            if let Some(fmla) = parse_attr(e, "fmla") {
                                if let Some(val_str) = fmla.trim().strip_prefix("val ") {
                                    if let Ok(v) = val_str.trim().parse::<f64>() {
                                        cur_el.corner_radius_pct = (v / 1000.0).clamp(0.0, 50.0);
                                    }
                                }
                            }
                        }
                    }
                    "a:prstGeom" if in_sp => {
                        if let Some(prst) = parse_attr(e, "prst") {
                            let mapped = kind_of_preset(prst);
                            if cur_el.kind != "textbox" || mapped != "rect" {
                                cur_el.kind = mapped;
                            }
                        }
                    }
                    "a:custGeom" if in_sp => {
                        in_cust_geom = true;
                        cur_el.kind = "freeform".into();
                        cur_el.custom_path.clear();
                    }
                    "a:path" if in_cust_geom => {
                        cust_path_w = parse_attr(e, "w")
                            .and_then(|s| s.parse::<f64>().ok())
                            .filter(|&v| v > 0.0)
                            .unwrap_or_else(|| (cur_el.w_pt * EMU_PER_PT).max(1.0));
                        cust_path_h = parse_attr(e, "h")
                            .and_then(|s| s.parse::<f64>().ok())
                            .filter(|&v| v > 0.0)
                            .unwrap_or_else(|| (cur_el.h_pt * EMU_PER_PT).max(1.0));
                    }
                    "a:moveTo" if in_cust_geom => {
                        cust_cmd_op = "M".into();
                        cust_cmd_pts.clear();
                    }
                    "a:lnTo" if in_cust_geom => {
                        cust_cmd_op = "L".into();
                        cust_cmd_pts.clear();
                    }
                    "a:cubicBezTo" if in_cust_geom => {
                        cust_cmd_op = "C".into();
                        cust_cmd_pts.clear();
                    }
                    "a:quadBezTo" if in_cust_geom => {
                        cust_cmd_op = "Q".into();
                        cust_cmd_pts.clear();
                    }
                    "a:arcTo" if in_cust_geom => {
                        if let (Some(wr), Some(hr), Some(sa), Some(sw)) = (
                            parse_attr(e, "wR").and_then(|s| s.parse::<f64>().ok()),
                            parse_attr(e, "hR").and_then(|s| s.parse::<f64>().ok()),
                            parse_attr(e, "stAng").and_then(|s| s.parse::<f64>().ok()),
                            parse_attr(e, "swAng").and_then(|s| s.parse::<f64>().ok()),
                        ) {
                            let nwr = ((wr / cust_path_w) * 10000.0).round() / 10000.0;
                            let nhr = ((hr / cust_path_h) * 10000.0).round() / 10000.0;
                            let st_deg = ((sa / 60000.0) * 100.0).round() / 100.0;
                            let sw_deg = ((sw / 60000.0) * 100.0).round() / 100.0;
                            cur_el.custom_path.push(PptPathCmd {
                                op: "A".into(),
                                pts: vec![[nwr, nhr], [st_deg, sw_deg]],
                            });
                        }
                    }
                    "a:prstDash" if in_ln => {
                        if let Some(val) = parse_attr(e, "val") {
                            cur_el.stroke_dash = match val.as_str() {
                                "sysDot" | "dot" => "dot".into(),
                                "solid" => String::new(),
                                _ => "dash".into(),
                            };
                        }
                    }
                    "a:rPr" if in_sp => {
                        in_rpr = true;
                        if let Some(sz) = parse_attr(e, "sz").and_then(|v| v.parse::<f64>().ok()) {
                            cur_el.font_size_pt = sz / 100.0;
                        }
                        if parse_attr(e, "b").as_deref() == Some("1") {
                            cur_el.bold = true;
                        }
                        if parse_attr(e, "i").as_deref() == Some("1") {
                            cur_el.italic = true;
                        }
                        if let Some(u) = parse_attr(e, "u") {
                            if !u.is_empty() && u != "none" {
                                cur_el.underline = true;
                                if u != "sng" {
                                    cur_el.underline_style = u;
                                }
                            }
                        }
                        if let Some(st) = parse_attr(e, "strike") {
                            if st == "dblStrike" {
                                cur_el.double_strike = true;
                                cur_el.strike = true;
                            } else if !st.is_empty() && st != "noStrike" {
                                cur_el.strike = true;
                            }
                        }
                        match parse_attr(e, "cap").as_deref() {
                            Some("all") => cur_el.all_caps = true,
                            Some("small") => cur_el.small_caps = true,
                            _ => {}
                        }
                        if let Some(bl) =
                            parse_attr(e, "baseline").and_then(|v| v.parse::<f64>().ok())
                        {
                            let pct = (bl / 1000.0).round().clamp(-100.0, 100.0) as i32;
                            if pct != 0 {
                                cur_el.text_baseline_pct = pct;
                            }
                        }
                        if let Some(spc) = parse_attr(e, "spc").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.char_spacing_pt = (spc / 100.0).clamp(-20.0, 100.0);
                        }
                        if let Some(kn) = parse_attr(e, "kern").and_then(|v| v.parse::<f64>().ok())
                        {
                            if kn > 0.0 {
                                cur_el.kern_pt = (kn / 100.0 * 100.0).round() / 100.0;
                            }
                        }
                    }
                    "a:bodyPr" if in_sp => {
                        if parse_attr(e, "wrap").as_deref() == Some("none") {
                            cur_el.text_no_wrap = true;
                        }
                        if parse_attr(e, "upright").as_deref() == Some("1") {
                            cur_el.text_upright = true;
                        }
                        if parse_attr(e, "anchorCtr").as_deref() == Some("1") {
                            cur_el.text_anchor_ctr = true;
                        }
                        if let Some(rot) = parse_attr(e, "rot").and_then(|v| v.parse::<f64>().ok())
                        {
                            if rot.abs() > 1.0 {
                                cur_el.text_body_rot_deg = (rot / 60000.0 * 100.0).round() / 100.0;
                            }
                        }
                        if parse_attr(e, "compatLnSpc").as_deref() == Some("1") {
                            cur_el.text_compat_ln_spc = true;
                        }
                        if parse_attr(e, "forceAA").as_deref() == Some("1") {
                            cur_el.text_force_aa = true;
                        }
                        if parse_attr(e, "fromWordArt").as_deref() == Some("1") {
                            cur_el.text_from_wordart = true;
                        }
                        if let Some(vt) = parse_attr(e, "vert") {
                            if matches!(vt.as_str(), "vert" | "vert270" | "eaVert") {
                                cur_el.text_vertical = vt;
                            }
                        }
                        if let Some(an) = parse_attr(e, "anchor") {
                            cur_el.vertical_align = match an.as_str() {
                                "ctr" => "middle".into(),
                                "b" => "bottom".into(),
                                "t" => "top".into(),
                                _ => cur_el.vertical_align.clone(),
                            };
                        }
                        if let Some(nc) = parse_attr(e, "numCol").and_then(|v| v.parse::<u8>().ok())
                        {
                            cur_el.text_columns = nc.clamp(1, 3);
                        }
                        if let Some(v) = parse_attr(e, "lIns").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.margin_left_pt = (v / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                        if let Some(v) = parse_attr(e, "rIns").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.margin_right_pt = (v / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                        if let Some(v) = parse_attr(e, "tIns").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.margin_top_pt = (v / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                        if let Some(v) = parse_attr(e, "bIns").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.margin_bottom_pt = (v / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                    }
                    "a:p" if in_sp => {
                        cur_p_bullet = false;
                        cur_p_numbered = false;
                    }
                    "p:ph" if in_sp => {
                        cur_ph_type = parse_attr(e, "type").unwrap_or_else(|| "obj".into());
                        cur_el.placeholder_idx = parse_attr(e, "idx")
                            .and_then(|v| v.parse().ok())
                            .unwrap_or(0);
                    }
                    "a:br" if in_sp => cur_line.push('\n'),
                    "a:fld" if in_sp => {
                        if parse_attr(e, "type").as_deref() == Some("slidenum")
                            && cur_ph_type.is_empty()
                        {
                            cur_ph_type = "sldNum".into();
                        }
                    }
                    "a:buFont" if in_sp => {
                        if let Some(tf) = parse_attr(e, "typeface") {
                            let clean = tf.trim();
                            if !clean.is_empty() && !clean.eq_ignore_ascii_case("Arial") {
                                cur_el.bullet_font = clean.to_string();
                            }
                        }
                    }
                    "a:buBlip" if in_sp => {
                        in_bu_blip = true;
                        cur_p_bullet = true;
                        cur_el.list_kind = "bullet".into();
                    }
                    "a:blip" if in_bu_blip => {
                        if let Some(rid) = parse_attr(e, "embed") {
                            if let Some(target) = slide_rels.get(&rid) {
                                let fname = Path::new(target)
                                    .file_name()
                                    .and_then(|n| n.to_str())
                                    .unwrap_or("image.png")
                                    .to_string();
                                cur_el.bullet_image_name = fname;
                            }
                        }
                    }
                    "a:blip" if in_sp_blip_fill => {
                        if let Some(rid) = parse_attr(e, "embed") {
                            if let Some(target) = slide_rels.get(&rid) {
                                let fname = Path::new(target)
                                    .file_name()
                                    .and_then(|n| n.to_str())
                                    .unwrap_or("image.png")
                                    .to_string();
                                cur_el.fill_image_name = fname;
                            }
                        }
                    }
                    "a:buChar" if in_sp => {
                        cur_p_bullet = true;
                        if cur_el.list_kind.is_empty() {
                            cur_el.list_kind = "bullet".into();
                        }
                        if let Some(ch) = parse_attr(e, "char") {
                            if !ch.is_empty() && ch != "•" {
                                cur_el.bullet_char = ch;
                            }
                        }
                    }
                    "a:buAutoNum" if in_sp => {
                        cur_p_numbered = true;
                        cur_el.list_kind = "numbered".into();
                        if let Some(tp) = parse_attr(e, "type") {
                            let clean = tp.trim();
                            if !clean.is_empty() && clean != "arabicPeriod" {
                                cur_el.bullet_num_type = clean.to_string();
                            }
                        }
                        if let Some(sa) =
                            parse_attr(e, "startAt").and_then(|v| v.parse::<u32>().ok())
                        {
                            if sa >= 1 {
                                cur_el.bullet_start_at = sa;
                            }
                        }
                    }
                    "a:buNone" if in_sp => {
                        cur_p_bullet = false;
                        cur_p_numbered = false;
                    }
                    "a:pPr" if in_sp => {
                        if let Some(al) = parse_attr(e, "algn") {
                            cur_el.align = match al.as_str() {
                                "ctr" => "center",
                                "r" => "right",
                                _ => "left",
                            }
                            .into();
                        }
                        if parse_attr(e, "rtl").as_deref() == Some("1") {
                            cur_el.rtl = true;
                        }
                        let mar_l_raw = parse_attr(e, "marL").and_then(|v| v.parse::<f64>().ok());
                        let ind_raw = parse_attr(e, "indent").and_then(|v| v.parse::<f64>().ok());
                        let is_default_bullet_pair = mar_l_raw
                            .map(|v| (v - 228600.0).abs() < 1.0)
                            .unwrap_or(false)
                            && ind_raw.map(|v| (v + 228600.0).abs() < 1.0).unwrap_or(false);
                        if !is_default_bullet_pair {
                            if let Some(ml) = mar_l_raw {
                                if ml > 0.0 {
                                    cur_el.para_left_indent_pt =
                                        (ml / EMU_PER_PT * 100.0).round() / 100.0;
                                }
                            }
                            if let Some(ind) = ind_raw {
                                if ind.abs() > 0.5 {
                                    cur_el.para_first_line_indent_pt =
                                        (ind / EMU_PER_PT * 100.0).round() / 100.0;
                                }
                            }
                        }
                        if let Some(dt) =
                            parse_attr(e, "defTabSz").and_then(|v| v.parse::<f64>().ok())
                        {
                            if dt > 0.0 {
                                cur_el.para_def_tab_sz_pt =
                                    (dt / EMU_PER_PT * 100.0).round() / 100.0;
                            }
                        }
                        if let Some(mr) = parse_attr(e, "marR").and_then(|v| v.parse::<f64>().ok())
                        {
                            if mr > 0.0 {
                                cur_el.para_right_indent_pt =
                                    (mr / EMU_PER_PT * 100.0).round() / 100.0;
                            }
                        }
                        if let Some(lv) = parse_attr(e, "lvl").and_then(|v| v.parse::<u8>().ok()) {
                            if lv > 0 && lv <= 8 {
                                cur_el.para_indent_level = lv;
                            }
                        }
                    }
                    "a:lnSpc" if in_sp => in_ln_spc = true,
                    "a:spcBef" if in_sp => in_spc_bef = true,
                    "a:spcAft" if in_sp => in_spc_aft = true,
                    "a:t" => in_t = true,
                    "p:transition" if !in_mc_fallback => {
                        if let Some(spd) = parse_attr(e, "spd") {
                            slide.transition_ms = match spd.as_str() {
                                "slow" => 1000,
                                "fast" => 250,
                                _ => 500,
                            };
                        }
                        if let Some(dur) = parse_attr(e, "dur").and_then(|v| v.parse::<u32>().ok())
                        {
                            if dur > 0 {
                                slide.transition_duration_ms = dur;
                            }
                        }
                        if let Some(adv) =
                            parse_attr(e, "advTm").and_then(|v| v.parse::<u32>().ok())
                        {
                            slide.advance_after_ms = adv;
                        }
                        if parse_attr(e, "advClick").as_deref() == Some("0") {
                            slide.disable_advance_on_click = true;
                        }
                    }
                    "p:fade" if !in_mc_fallback => slide.transition = "fade".into(),
                    "p:push" if !in_mc_fallback => {
                        slide.transition = "push".into();
                        if let Some(d) = parse_attr(e, "dir") {
                            if matches!(d.as_str(), "l" | "r" | "u" | "d") {
                                slide.transition_dir = d;
                            }
                        }
                    }
                    "p:wipe" if !in_mc_fallback => {
                        slide.transition = "wipe".into();
                        if let Some(d) = parse_attr(e, "dir") {
                            if matches!(d.as_str(), "l" | "r" | "u" | "d") {
                                slide.transition_dir = d;
                            }
                        }
                    }
                    "p:split" if !in_mc_fallback => slide.transition = "split".into(),
                    "p:cut" if !in_mc_fallback => slide.transition = "cut".into(),
                    "p:wheel" if !in_mc_fallback => slide.transition = "wheel".into(),
                    "p:zoom" if !in_mc_fallback => {
                        slide.transition = "zoom".into();
                        if let Some(d) = parse_attr(e, "dir") {
                            if matches!(d.as_str(), "in" | "out") {
                                slide.transition_dir = d;
                            }
                        }
                    }
                    "p159:morph" if !in_mc_fallback => slide.transition = "morph".into(),
                    "p:blinds" if !in_mc_fallback => slide.transition = "blinds".into(),
                    "p:checker" if !in_mc_fallback => slide.transition = "checker".into(),
                    "p:dissolve" if !in_mc_fallback => slide.transition = "dissolve".into(),
                    "p:comb" if !in_mc_fallback => slide.transition = "comb".into(),
                    "p:strips" if !in_mc_fallback => slide.transition = "strips".into(),
                    "p:cover" if !in_mc_fallback => slide.transition = "cover".into(),
                    "p:pull" if !in_mc_fallback => slide.transition = "pull".into(),
                    "p:plus" if !in_mc_fallback => slide.transition = "plus".into(),
                    "p:diamond" if !in_mc_fallback => slide.transition = "diamond".into(),
                    "p:circle" if !in_mc_fallback => slide.transition = "circle".into(),
                    "p:wedge" if !in_mc_fallback => slide.transition = "wedge".into(),
                    "p:newsflash" if !in_mc_fallback => slide.transition = "newsflash".into(),
                    "p:randomBar" if !in_mc_fallback => slide.transition = "random_bar".into(),
                    "p14:vortex" if !in_mc_fallback => slide.transition = "vortex".into(),
                    "p14:cube" if !in_mc_fallback => slide.transition = "cube".into(),
                    "p14:doors" if !in_mc_fallback => slide.transition = "doors".into(),
                    "p14:ripple" if !in_mc_fallback => slide.transition = "ripple".into(),
                    "p14:honeycomb" if !in_mc_fallback => slide.transition = "honeycomb".into(),
                    "p14:glitter" if !in_mc_fallback => slide.transition = "glitter".into(),
                    "p14:gallery" if !in_mc_fallback => slide.transition = "gallery".into(),
                    "p:snd" if !in_mc_fallback => {
                        let resolved = parse_attr(e, "embed")
                            .and_then(|rid| slide_rels.get(&rid))
                            .and_then(|tgt| tgt.rsplit('/').next())
                            .map(|s| s.to_string())
                            .or_else(|| parse_attr(e, "name"))
                            .unwrap_or_default();
                        if !resolved.trim().is_empty() {
                            slide.transition_sound_name = resolved;
                        }
                    }
                    "a:stCxn" if in_sp => {
                        if let Some(cid) = parse_attr(e, "id") {
                            cur_el.start_conn_id = cid;
                        }
                        if let Some(idx) = parse_attr(e, "idx").and_then(|v| v.parse::<u32>().ok())
                        {
                            cur_el.start_conn_idx = idx;
                        }
                    }
                    "a:endCxn" if in_sp => {
                        if let Some(cid) = parse_attr(e, "id") {
                            cur_el.end_conn_id = cid;
                        }
                        if let Some(idx) = parse_attr(e, "idx").and_then(|v| v.parse::<u32>().ok())
                        {
                            cur_el.end_conn_idx = idx;
                        }
                    }
                    "a:latin" if in_sp && in_rpr => {
                        if let Some(font) =
                            parse_attr(e, "typeface").filter(|f| !f.starts_with('+'))
                        {
                            cur_el.font_family = font;
                        }
                    }
                    "a:srgbClr" => {
                        if let Some(val) = parse_attr(e, "val") {
                            let hex = format!("#{val}");
                            if in_anim_clr && in_anim_clr_to {
                                cur_anim_color = hex.to_ascii_uppercase();
                                if !cur_anim_spid.is_empty() {
                                    if let Some(ent) = timing_anims.get_mut(&cur_anim_spid) {
                                        ent.color = cur_anim_color.clone();
                                    }
                                }
                            } else if in_tc && in_tc_rpr {
                                tc_text_color = hex.to_ascii_uppercase();
                            } else if in_tc && in_tc_pr && in_tc_ln && tc_diag_mode == 1 {
                                tc_diag_down = hex.to_ascii_uppercase();
                            } else if in_tc && in_tc_pr && in_tc_ln && tc_diag_mode == 2 {
                                tc_diag_up = hex.to_ascii_uppercase();
                            } else if in_tc && in_tc_pr && !in_tc_ln {
                                tc_fill = hex.to_ascii_uppercase();
                            } else if in_blip && in_clr_change && in_clr_from {
                                clr_change_from = hex;
                            } else if in_blip && in_clr_change && in_clr_to {
                                clr_change_to = hex;
                            } else if in_blip && in_duotone {
                                duotone_colors.push(hex);
                            } else if in_bg && in_patt_fill {
                                if in_patt_fg {
                                    slide.bg_pattern_fg = hex;
                                } else if in_patt_bg {
                                    slide.bg_pattern_bg = hex;
                                }
                            } else if in_bg && in_grad_fill {
                                grad_stops.push(hex);
                            } else if in_bg {
                                slide.bg_color = hex;
                            } else if in_bu_clr {
                                cur_el.bullet_color = hex;
                            } else if in_ln {
                                cur_el.stroke_color = hex;
                            } else if in_sp_pr && in_extrusion_clr {
                                cur_el.extrusion_color = hex;
                            } else if in_sp_pr && in_contour_clr {
                                cur_el.contour_color = hex;
                            } else if in_sp_pr && in_glow {
                                cur_el.glow_color = hex;
                            } else if in_sp_pr && in_prst_shdw {
                                cur_el.preset_shadow_color = hex.to_ascii_uppercase();
                            } else if in_sp_pr && in_sp_patt_fill {
                                if in_sp_patt_fg {
                                    cur_el.fill_pattern_fg = hex;
                                } else if in_sp_patt_bg {
                                    cur_el.fill_pattern_bg = hex;
                                }
                            } else if in_sp_pr && in_sp_grad_fill && !in_effect_lst {
                                sp_grad_stops.push((cur_sp_gs_pos, hex));
                            } else if in_sp_pr && !in_effect_lst {
                                cur_el.fill_color = hex;
                            } else if in_rpr && in_rpr_ln {
                                cur_el.text_outline_color = hex;
                            } else if in_rpr && in_rpr_glow {
                                cur_el.text_glow_color = hex;
                            } else if in_rpr && in_rpr_highlight {
                                cur_el.text_highlight = hex;
                            } else if in_sp && !in_effect_lst && !in_rpr_effect_lst {
                                cur_el.text_color = hex;
                            }
                        }
                    }
                    "c:chart" if in_gf => {
                        if let Some(rid) = parse_attr(e, "id") {
                            if let Some(cdata) = charts_by_rid.get(&rid) {
                                cur_el.kind = "chart".into();
                                if cur_el.id.starts_with("tbl") {
                                    cur_el.id = format!("cht{}", &cur_el.id[3..]);
                                }
                                cur_el.chart = Some(cdata.clone());
                            }
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Empty(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                match tag {
                    "p:cTn" if in_timing => {
                        match parse_attr(e, "nodeType").as_deref() {
                            Some("mainSeq") => {
                                in_main_seq = true;
                                in_interactive_seq = false;
                            }
                            Some("interactiveSeq") => {
                                in_interactive_seq = true;
                                in_main_seq = false;
                            }
                            _ => {}
                        }
                        let pcls = parse_attr(e, "presetClass").unwrap_or_default();
                        if matches!(pcls.as_str(), "entr" | "emph" | "path") {
                            if let Some(pid) = parse_attr(e, "presetID") {
                                cur_preset_anim = match (pcls.as_str(), pid.as_str()) {
                                    ("path", _) => "motion".to_string(),
                                    ("emph", "8") => "spin".to_string(),
                                    ("emph", "6") => "grow_shrink".to_string(),
                                    ("emph", "7") => "fill_color".to_string(),
                                    _ => preset_id_to_anim(&pid).to_string(),
                                };
                                cur_preset_repeat = parse_attr(e, "repeatCount")
                                    .and_then(|s| s.parse::<u32>().ok())
                                    .map(|v| (v / 1000).max(if v > 0 { 1 } else { 0 }))
                                    .unwrap_or(0);
                                cur_preset_autorev =
                                    parse_attr(e, "autoRev").as_deref() == Some("1");
                            }
                        }
                    }
                    "p:by" if in_anim_scale => {
                        if let Some(xv) = parse_attr(e, "x").and_then(|s| s.parse::<f64>().ok()) {
                            cur_anim_scale_pct = (xv / 1000.0 * 100.0).round() / 100.0;
                            if !cur_anim_spid.is_empty() {
                                if let Some(ent) = timing_anims.get_mut(&cur_anim_spid) {
                                    ent.scale_pct = cur_anim_scale_pct;
                                }
                            }
                        }
                    }
                    "a:tile" if in_sp_blip_fill => {
                        cur_el.fill_image_tile = true;
                    }
                    "p:spTgt" if in_timing => {
                        if let Some(sid) = parse_attr(e, "spid") {
                            if in_media_node {
                                audio_media_vols.insert(sid, cur_media_vol);
                            } else if in_play_cmd && in_main_seq && !in_interactive_seq {
                                audio_auto_spids.insert(sid, true);
                            } else if !cur_preset_anim.is_empty() {
                                cur_anim_spid = sid.clone();
                                timing_anims.entry(sid).or_insert_with(|| ParsedTimingAnim {
                                    anim: cur_preset_anim.clone(),
                                    repeat: cur_preset_repeat,
                                    autorev: cur_preset_autorev,
                                    motion_path: cur_anim_motion_path.clone(),
                                    color: cur_anim_color.clone(),
                                    scale_pct: cur_anim_scale_pct,
                                    spin_deg: cur_anim_spin_deg,
                                });
                            }
                        }
                    }
                    "a:audioFile" if in_pic => {
                        cur_el.kind = "audio".into();
                        if let Some(rid) = parse_attr(e, "link") {
                            if let Some(tgt) = slide_rels.get(&rid) {
                                if let Some(fname) =
                                    Path::new(tgt).file_name().and_then(|s| s.to_str())
                                {
                                    cur_el.audio_name = fname.to_string();
                                }
                            }
                        }
                    }
                    "p14:media" if in_pic => {
                        if let Some(rid) = parse_attr(e, "embed") {
                            if let Some(tgt) = slide_rels.get(&rid) {
                                if let Some(fname) =
                                    Path::new(tgt).file_name().and_then(|s| s.to_str())
                                {
                                    cur_el.kind = "audio".into();
                                    cur_el.audio_name = fname.to_string();
                                }
                            }
                        }
                    }
                    "p:cNvPr" if in_sp || in_pic || in_gf => {
                        if let Some(sid) = parse_attr(e, "id") {
                            cur_spid = sid;
                        }
                        cur_el.name = parse_attr(e, "name").unwrap_or_default();
                        cur_el.source_text = parse_attr(e, "hmsText").unwrap_or_default();
                        cur_el.paint =
                            parse_attr(e, "hmsFill").and_then(|v| serde_json::from_str(&v).ok());
                        cur_el.connector = parse_attr(e, "hmsConnector").unwrap_or_default();
                        cur_el.source_shape = parse_attr(e, "hmsShape").unwrap_or_default();
                        cur_el.object_index =
                            parse_attr(e, "hmsObject").and_then(|v| v.parse().ok());
                        cur_el.groups = parse_attr(e, "hmsGroup")
                            .map_or_else(Vec::new, |v| ppt_inherit::groups(&v));
                        if parse_attr(e, "hidden").as_deref() == Some("1") {
                            cur_el.hidden = true;
                        }
                        if let Some(d) = parse_attr(e, "descr") {
                            let anim = parse_hms_anim_from_descr(&d);
                            if !anim.is_empty() {
                                cur_el.animation = anim;
                            }
                            let alt = parse_alt_text_from_descr(&d);
                            if !alt.is_empty() {
                                cur_el.alt_text = alt;
                            }
                        }
                    }
                    "a:xfrm" | "p:xfrm" if in_sp || in_pic || in_gf => {
                        if let Some(rot) = parse_attr(e, "rot").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.rotation_deg = (rot / 60000.0 * 10.0).round() / 10.0;
                        }
                        if parse_attr(e, "flipH").as_deref() == Some("1") {
                            cur_el.flip_h = true;
                        }
                        if parse_attr(e, "flipV").as_deref() == Some("1") {
                            cur_el.flip_v = true;
                        }
                    }
                    "a:spcPct" if in_ln_spc && in_sp => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.line_spacing = (v / 100000.0).clamp(0.5, 4.0);
                        }
                    }
                    // A share of the line, which is 1.2 times as high as the letters
                    "a:spcPct" if in_spc_bef && in_sp => spc_bef_pct = parse_pct(e),
                    "a:spcPct" if in_spc_aft && in_sp => spc_aft_pct = parse_pct(e),
                    "a:spcPts" if in_spc_bef && in_sp => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.space_before_pt = (v / 100.0).clamp(0.0, 72.0);
                        }
                    }
                    "a:spcPts" if in_spc_aft && in_sp => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.space_after_pt = (v / 100.0).clamp(0.0, 72.0);
                        }
                    }
                    "a:lin" if in_bg && in_grad_fill => {
                        if let Some(ang) = parse_attr(e, "ang").and_then(|s| s.parse::<f64>().ok())
                        {
                            slide.bg_gradient_angle_deg = (ang / 60000.0).rem_euclid(360.0);
                        }
                    }
                    "a:lin" if in_sp_pr && in_sp_grad_fill => {
                        if let Some(ang) = parse_attr(e, "ang").and_then(|s| s.parse::<f64>().ok())
                        {
                            cur_el.fill_gradient_angle_deg = (ang / 60000.0).rem_euclid(360.0);
                        }
                    }
                    "a:path" if in_sp_pr && in_sp_grad_fill => {
                        if let Some(pt) = parse_attr(e, "path") {
                            if matches!(pt.as_str(), "circle" | "rect" | "shape") {
                                cur_el.fill_gradient_type = pt;
                            }
                        }
                    }
                    "a:gridCol" if in_tbl => {
                        if let Some(w) = parse_attr(e, "w").and_then(|v| v.parse::<f64>().ok()) {
                            cur_el.table_col_widths_pt.push(w / EMU_PER_PT);
                        }
                    }
                    "a:off" => {
                        if let Some(x) = parse_attr(e, "x").and_then(|v| v.parse::<f64>().ok()) {
                            cur_el.x_pt = x / EMU_PER_PT;
                        }
                        if let Some(y) = parse_attr(e, "y").and_then(|v| v.parse::<f64>().ok()) {
                            cur_el.y_pt = y / EMU_PER_PT;
                        }
                    }
                    "a:ext" => {
                        if let Some(w) = parse_attr(e, "cx").and_then(|v| v.parse::<f64>().ok()) {
                            cur_el.w_pt = w / EMU_PER_PT;
                        }
                        if let Some(h) = parse_attr(e, "cy").and_then(|v| v.parse::<f64>().ok()) {
                            cur_el.h_pt = h / EMU_PER_PT;
                        }
                    }
                    "a:prstGeom" if in_sp => {
                        if let Some(prst) = parse_attr(e, "prst") {
                            let mapped = kind_of_preset(prst);
                            if cur_el.kind != "textbox" || mapped != "rect" {
                                cur_el.kind = mapped;
                            }
                        }
                    }
                    "p:nvSpPr" | "p:cNvSpPr" => {
                        if parse_attr(e, "txBox").as_deref() == Some("1") {
                            is_text_box = true;
                            cur_el.kind = "textbox".into();
                        }
                    }
                    "p:ph" if in_sp => {
                        cur_ph_type = parse_attr(e, "type").unwrap_or_else(|| "obj".into());
                        cur_el.placeholder_idx = parse_attr(e, "idx")
                            .and_then(|v| v.parse().ok())
                            .unwrap_or(0);
                    }
                    "a:buFont" if in_sp => {
                        if let Some(tf) = parse_attr(e, "typeface") {
                            let clean = tf.trim();
                            if !clean.is_empty() && !clean.eq_ignore_ascii_case("Arial") {
                                cur_el.bullet_font = clean.to_string();
                            }
                        }
                    }
                    "a:buBlip" if in_sp => {
                        in_bu_blip = true;
                        cur_p_bullet = true;
                        cur_el.list_kind = "bullet".into();
                    }
                    "a:blip" if in_bu_blip => {
                        if let Some(rid) = parse_attr(e, "embed") {
                            if let Some(target) = slide_rels.get(&rid) {
                                let fname = Path::new(target)
                                    .file_name()
                                    .and_then(|n| n.to_str())
                                    .unwrap_or("image.png")
                                    .to_string();
                                cur_el.bullet_image_name = fname;
                            }
                        }
                    }
                    "a:blip" if in_sp_blip_fill => {
                        if let Some(rid) = parse_attr(e, "embed") {
                            if let Some(target) = slide_rels.get(&rid) {
                                let fname = Path::new(target)
                                    .file_name()
                                    .and_then(|n| n.to_str())
                                    .unwrap_or("image.png")
                                    .to_string();
                                cur_el.fill_image_name = fname;
                            }
                        }
                    }
                    "a:buChar" if in_sp => {
                        cur_p_bullet = true;
                        if cur_el.list_kind.is_empty() {
                            cur_el.list_kind = "bullet".into();
                        }
                        if let Some(ch) = parse_attr(e, "char") {
                            if !ch.is_empty() && ch != "•" {
                                cur_el.bullet_char = ch;
                            }
                        }
                    }
                    "a:buAutoNum" if in_sp => {
                        cur_p_numbered = true;
                        cur_el.list_kind = "numbered".into();
                        if let Some(tp) = parse_attr(e, "type") {
                            let clean = tp.trim();
                            if !clean.is_empty() && clean != "arabicPeriod" {
                                cur_el.bullet_num_type = clean.to_string();
                            }
                        }
                        if let Some(sa) =
                            parse_attr(e, "startAt").and_then(|v| v.parse::<u32>().ok())
                        {
                            if sa >= 1 {
                                cur_el.bullet_start_at = sa;
                            }
                        }
                    }
                    "a:buNone" if in_sp => {
                        cur_p_bullet = false;
                        cur_p_numbered = false;
                    }
                    "a:buSzPct" if in_sp => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                            let pct = (v / 1000.0).round() as u32;
                            if (25..=400).contains(&pct) {
                                cur_el.bullet_size_pct = pct;
                            }
                        }
                    }
                    "a:buSzPts" if in_sp => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                            if v > 0.0 {
                                cur_el.bullet_size_pt = (v / 100.0 * 100.0).round() / 100.0;
                            }
                        }
                    }
                    "a:ds" if in_ln && in_cust_dash => {
                        if let (Some(d), Some(sp)) = (
                            parse_attr(e, "d").and_then(|v| v.parse::<u32>().ok()),
                            parse_attr(e, "sp").and_then(|v| v.parse::<u32>().ok()),
                        ) {
                            cur_el.stroke_custom_dash.push((d / 1000, sp / 1000));
                        }
                    }
                    "a:grayscl" if in_blip => cur_el.img_grayscale = true,
                    "a:alphaModFix" if in_blip => {
                        if let Some(amt) = parse_attr(e, "amt").and_then(|v| v.parse::<f64>().ok())
                        {
                            let pct = (amt / 1000.0 * 100.0).round() / 100.0;
                            if pct > 0.0 && pct < 100.0 {
                                cur_el.img_alpha_pct = pct;
                            }
                        }
                    }
                    "a:alpha" if in_blip && in_clr_change && in_clr_to => {
                        if parse_attr(e, "val").as_deref() == Some("0") {
                            clr_change_to_alpha_zero = true;
                        }
                    }
                    "a:blur" if in_blip => {
                        if let Some(rad) = parse_attr(e, "rad").and_then(|v| v.parse::<f64>().ok())
                        {
                            if rad > 0.0 {
                                cur_el.img_blur_pt = (rad / EMU_PER_PT * 10.0).round() / 10.0;
                            }
                        }
                    }
                    "a:camera" if in_sp_pr && in_scene3d => {
                        if let Some(prst) = parse_attr(e, "prst") {
                            if !prst.trim().is_empty() {
                                cur_el.camera_preset = prst.trim().to_string();
                            }
                        }
                    }
                    "a:rot" if in_sp_pr && in_scene3d => {
                        if let Some(v) = parse_attr(e, "lat").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.camera_rot_lat_deg = (v / 60000.0 * 100.0).round() / 100.0;
                        }
                        if let Some(v) = parse_attr(e, "lon").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.camera_rot_lon_deg = (v / 60000.0 * 100.0).round() / 100.0;
                        }
                        if let Some(v) = parse_attr(e, "rev").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.camera_rot_rev_deg = (v / 60000.0 * 100.0).round() / 100.0;
                        }
                    }
                    "a:lightRig" if in_sp_pr && in_scene3d => {
                        if let Some(rig) = parse_attr(e, "rig") {
                            if !rig.trim().is_empty() {
                                cur_el.light_rig = rig.trim().to_string();
                            }
                        }
                        if let Some(dir) = parse_attr(e, "dir") {
                            if !dir.trim().is_empty() {
                                cur_el.light_dir = dir.trim().to_string();
                            }
                        }
                    }
                    "a:biLevel" if in_blip => {
                        if let Some(t) = parse_attr(e, "thresh").and_then(|v| v.parse::<f64>().ok())
                        {
                            let pct = (t / 1000.0).round() as u32;
                            if (1..=100).contains(&pct) {
                                cur_el.img_bilevel_thresh = pct;
                            }
                        }
                    }
                    "a:lum" if in_blip => {
                        if let Some(b) = parse_attr(e, "bright").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.img_brightness_pct =
                                (b / 1000.0).round().clamp(-100.0, 100.0) as i32;
                        }
                        if let Some(c) =
                            parse_attr(e, "contrast").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.img_contrast_pct =
                                (c / 1000.0).round().clamp(-100.0, 100.0) as i32;
                        }
                    }
                    "a:gd" if in_av_lst => {
                        if parse_attr(e, "name").as_deref() == Some("adj") {
                            if let Some(fmla) = parse_attr(e, "fmla") {
                                if let Some(val_str) = fmla.trim().strip_prefix("val ") {
                                    if let Ok(v) = val_str.trim().parse::<f64>() {
                                        cur_el.corner_radius_pct = (v / 1000.0).clamp(0.0, 50.0);
                                    }
                                }
                            }
                        }
                    }
                    "a:hlinkClick" if in_cnv_pr => {
                        if let Some(tip) = parse_attr(e, "tooltip") {
                            if !tip.trim().is_empty() {
                                cur_el.click_tooltip = tip;
                            }
                        }
                        if let Some(act) = parse_attr(e, "action") {
                            if let Some(j) = act.split("jump=").nth(1) {
                                cur_el.click_action = j.trim().to_string();
                            }
                        }
                        if let Some(rid) = parse_attr(e, "id") {
                            if !rid.is_empty() {
                                if let Some(url) = slide_rels.get(&rid) {
                                    cur_el.hyperlink = normalize_parsed_slide_hyperlink(url);
                                }
                            }
                        }
                    }
                    "a:hlinkHover" if in_cnv_pr => {
                        if let Some(tip) = parse_attr(e, "tooltip") {
                            if !tip.trim().is_empty() {
                                cur_el.hover_tooltip = tip;
                            }
                        }
                        if let Some(act) = parse_attr(e, "action") {
                            if let Some(j) = act.split("jump=").nth(1) {
                                cur_el.hover_action = j.trim().to_string();
                            } else if act.contains("hlinksldjump") {
                                if let Some(rid) = parse_attr(e, "id") {
                                    if let Some(url) = slide_rels.get(&rid) {
                                        cur_el.hover_action = normalize_parsed_slide_hyperlink(url);
                                    }
                                }
                            }
                        } else if let Some(rid) = parse_attr(e, "id") {
                            if !rid.is_empty() {
                                if let Some(url) = slide_rels.get(&rid) {
                                    cur_el.hover_action = normalize_parsed_slide_hyperlink(url);
                                }
                            }
                        }
                    }
                    "a:latin" if in_sp && in_rpr => {
                        if let Some(font) =
                            parse_attr(e, "typeface").filter(|f| !f.starts_with('+'))
                        {
                            cur_el.font_family = font;
                        }
                    }
                    "a:br" if in_sp => cur_line.push('\n'),
                    "a:srgbClr" => {
                        if let Some(val) = parse_attr(e, "val") {
                            let hex = format!("#{val}");
                            if in_anim_clr && in_anim_clr_to {
                                cur_anim_color = hex.to_ascii_uppercase();
                                if !cur_anim_spid.is_empty() {
                                    if let Some(ent) = timing_anims.get_mut(&cur_anim_spid) {
                                        ent.color = cur_anim_color.clone();
                                    }
                                }
                            } else if in_tc && in_tc_rpr {
                                tc_text_color = hex.to_ascii_uppercase();
                            } else if in_tc && in_tc_pr && in_tc_ln && tc_diag_mode == 1 {
                                tc_diag_down = hex.to_ascii_uppercase();
                            } else if in_tc && in_tc_pr && in_tc_ln && tc_diag_mode == 2 {
                                tc_diag_up = hex.to_ascii_uppercase();
                            } else if in_tc && in_tc_pr && !in_tc_ln {
                                tc_fill = hex.to_ascii_uppercase();
                            } else if in_blip && in_clr_change && in_clr_from {
                                clr_change_from = hex;
                            } else if in_blip && in_clr_change && in_clr_to {
                                clr_change_to = hex;
                            } else if in_blip && in_duotone {
                                duotone_colors.push(hex);
                            } else if in_bg && in_patt_fill {
                                if in_patt_fg {
                                    slide.bg_pattern_fg = hex;
                                } else if in_patt_bg {
                                    slide.bg_pattern_bg = hex;
                                }
                            } else if in_bg && in_grad_fill {
                                grad_stops.push(hex);
                            } else if in_bg {
                                slide.bg_color = hex;
                            } else if in_bu_clr {
                                cur_el.bullet_color = hex;
                            } else if in_ln {
                                cur_el.stroke_color = hex;
                            } else if in_sp_pr && in_extrusion_clr {
                                cur_el.extrusion_color = hex;
                            } else if in_sp_pr && in_contour_clr {
                                cur_el.contour_color = hex;
                            } else if in_sp_pr && in_glow {
                                cur_el.glow_color = hex;
                            } else if in_sp_pr && in_prst_shdw {
                                cur_el.preset_shadow_color = hex.to_ascii_uppercase();
                            } else if in_sp_pr && in_sp_patt_fill {
                                if in_sp_patt_fg {
                                    cur_el.fill_pattern_fg = hex;
                                } else if in_sp_patt_bg {
                                    cur_el.fill_pattern_bg = hex;
                                }
                            } else if in_sp_pr && in_sp_grad_fill && !in_effect_lst {
                                sp_grad_stops.push((cur_sp_gs_pos, hex));
                            } else if in_sp_pr && !in_effect_lst {
                                cur_el.fill_color = hex;
                            } else if in_rpr && in_rpr_ln {
                                cur_el.text_outline_color = hex;
                            } else if in_rpr && in_rpr_glow {
                                cur_el.text_glow_color = hex;
                            } else if in_rpr && in_rpr_highlight {
                                cur_el.text_highlight = hex;
                            } else if in_sp && !in_effect_lst && !in_rpr_effect_lst {
                                cur_el.text_color = hex;
                            }
                        }
                    }
                    "a:tab" if in_sp && in_tab_lst => {
                        if let Some(pos) = parse_attr(e, "pos").and_then(|v| v.parse::<f64>().ok())
                        {
                            let pos_pt = (pos / EMU_PER_PT * 100.0).round() / 100.0;
                            let align = match parse_attr(e, "algn").as_deref() {
                                Some("ctr") => "ctr",
                                Some("r") => "r",
                                Some("dec") => "dec",
                                _ => "l",
                            }
                            .to_string();
                            if !cur_el
                                .tab_stops
                                .iter()
                                .any(|t| (t.pos_pt - pos_pt).abs() < 0.05 && t.align == align)
                            {
                                cur_el.tab_stops.push(PptTabStop { pos_pt, align });
                            }
                        }
                    }
                    "a:pPr" if in_sp => {
                        if let Some(al) = parse_attr(e, "algn") {
                            cur_el.align = match al.as_str() {
                                "ctr" => "center",
                                "r" => "right",
                                _ => "left",
                            }
                            .into();
                        }
                        if parse_attr(e, "rtl").as_deref() == Some("1") {
                            cur_el.rtl = true;
                        }
                        let mar_l_raw = parse_attr(e, "marL").and_then(|v| v.parse::<f64>().ok());
                        let ind_raw = parse_attr(e, "indent").and_then(|v| v.parse::<f64>().ok());
                        let is_default_bullet_pair = mar_l_raw
                            .map(|v| (v - 228600.0).abs() < 1.0)
                            .unwrap_or(false)
                            && ind_raw.map(|v| (v + 228600.0).abs() < 1.0).unwrap_or(false);
                        if !is_default_bullet_pair {
                            if let Some(ml) = mar_l_raw {
                                if ml > 0.0 {
                                    cur_el.para_left_indent_pt =
                                        (ml / EMU_PER_PT * 100.0).round() / 100.0;
                                }
                            }
                            if let Some(ind) = ind_raw {
                                if ind.abs() > 0.5 {
                                    cur_el.para_first_line_indent_pt =
                                        (ind / EMU_PER_PT * 100.0).round() / 100.0;
                                }
                            }
                        }
                        if let Some(dt) =
                            parse_attr(e, "defTabSz").and_then(|v| v.parse::<f64>().ok())
                        {
                            if dt > 0.0 {
                                cur_el.para_def_tab_sz_pt =
                                    (dt / EMU_PER_PT * 100.0).round() / 100.0;
                            }
                        }
                        if let Some(mr) = parse_attr(e, "marR").and_then(|v| v.parse::<f64>().ok())
                        {
                            if mr > 0.0 {
                                cur_el.para_right_indent_pt =
                                    (mr / EMU_PER_PT * 100.0).round() / 100.0;
                            }
                        }
                        if let Some(lv) = parse_attr(e, "lvl").and_then(|v| v.parse::<u8>().ok()) {
                            if lv > 0 && lv <= 8 {
                                cur_el.para_indent_level = lv;
                            }
                        }
                    }
                    "a:round" if in_ln => cur_el.stroke_join = "round".into(),
                    "a:bevel" if in_ln => cur_el.stroke_join = "bevel".into(),
                    "a:miter" if in_ln => cur_el.stroke_join = "miter".into(),
                    "a:outerShdw" if in_sp_pr => cur_el.shadow = true,
                    "a:innerShdw" if in_sp_pr => cur_el.inner_shadow = true,
                    "a:prstShdw" if in_sp_pr => {
                        in_prst_shdw = true;
                        if let Some(prst) = parse_attr(e, "prst") {
                            if !prst.trim().is_empty() {
                                cur_el.preset_shadow = prst.trim().to_string();
                            }
                        }
                    }
                    "a:outerShdw" if in_rpr => cur_el.text_shadow = true,
                    "a:glow" if in_rpr => {
                        in_rpr_glow = true;
                        if let Some(rad) = parse_attr(e, "rad").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.text_glow_radius_pt = (rad / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                    }
                    "a:glow" if in_sp_pr => {
                        in_glow = true;
                        if let Some(rad) = parse_attr(e, "rad").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.glow_radius_pt = (rad / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                    }
                    "a:reflection" if in_sp_pr => cur_el.reflection = true,
                    "a:softEdge" if in_sp_pr => {
                        if let Some(rad) = parse_attr(e, "rad").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.soft_edge_pt = (rad / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                    }
                    "a:sp3d" if in_sp_pr => {
                        if let Some(eh) =
                            parse_attr(e, "extrusionH").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.extrusion_pt = (eh / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                        if let Some(cw) =
                            parse_attr(e, "contourW").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.contour_pt = (cw / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                        if let Some(mat) = parse_attr(e, "prstMaterial") {
                            if !mat.trim().is_empty() {
                                cur_el.material_preset = mat.trim().to_string();
                            }
                        }
                    }
                    "a:bevelT" if in_sp_pr => {
                        cur_el.bevel_preset =
                            parse_attr(e, "prst").unwrap_or_else(|| "circle".to_string());
                        if let Some(w) = parse_attr(e, "w").and_then(|v| v.parse::<f64>().ok()) {
                            cur_el.bevel_width_pt = (w / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                        if let Some(h) = parse_attr(e, "h").and_then(|v| v.parse::<f64>().ok()) {
                            cur_el.bevel_height_pt = (h / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                    }
                    "a:bevelB" if in_sp_pr => {
                        cur_el.bevel_bottom_preset =
                            parse_attr(e, "prst").unwrap_or_else(|| "circle".to_string());
                        if let Some(w) = parse_attr(e, "w").and_then(|v| v.parse::<f64>().ok()) {
                            cur_el.bevel_bottom_width_pt = (w / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                        if let Some(h) = parse_attr(e, "h").and_then(|v| v.parse::<f64>().ok()) {
                            cur_el.bevel_bottom_height_pt = (h / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                    }
                    "a:noAutofit" if in_sp => cur_el.text_autofit = "none".into(),
                    "a:normAutofit" if in_sp => {
                        cur_el.text_autofit = "shrink".into();
                        if let Some(fs) =
                            parse_attr(e, "fontScale").and_then(|v| v.parse::<f64>().ok())
                        {
                            if fs > 0.0 {
                                cur_el.autofit_font_scale_pct =
                                    (fs / 1000.0 * 100.0).round() / 100.0;
                            }
                        }
                        if let Some(lr) =
                            parse_attr(e, "lnSpcReduction").and_then(|v| v.parse::<f64>().ok())
                        {
                            if lr > 0.0 {
                                cur_el.autofit_ln_spc_reduction_pct =
                                    (lr / 1000.0 * 100.0).round() / 100.0;
                            }
                        }
                    }
                    "a:spAutoFit" if in_sp => cur_el.text_autofit = "resize".into(),
                    "a:prstTxWarp" if in_sp => {
                        if let Some(prst) = parse_attr(e, "prst") {
                            if !prst.is_empty() && prst != "textNoShape" {
                                cur_el.text_warp = prst;
                            }
                        }
                    }
                    "a:spLocks" if in_sp => {
                        if parse_attr(e, "noChangeAspect").as_deref() == Some("1") {
                            cur_el.lock_aspect_ratio = true;
                        }
                    }
                    "a:picLocks" if in_pic => {
                        if parse_attr(e, "noChangeAspect").as_deref() == Some("1") {
                            cur_el.lock_aspect_ratio = true;
                        }
                    }
                    "a:srcRect" if in_pic => {
                        if let Some(v) = parse_attr(e, "l").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.crop_left = ((v / 100000.0).clamp(0.0, 0.49) * 1_000_000.0)
                                .round()
                                / 1_000_000.0;
                        }
                        if let Some(v) = parse_attr(e, "t").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.crop_top = ((v / 100000.0).clamp(0.0, 0.49) * 1_000_000.0)
                                .round()
                                / 1_000_000.0;
                        }
                        if let Some(v) = parse_attr(e, "r").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.crop_right = ((v / 100000.0).clamp(0.0, 0.49) * 1_000_000.0)
                                .round()
                                / 1_000_000.0;
                        }
                        if let Some(v) = parse_attr(e, "b").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.crop_bottom = ((v / 100000.0).clamp(0.0, 0.49) * 1_000_000.0)
                                .round()
                                / 1_000_000.0;
                        }
                    }
                    "a:headEnd" if in_ln => {
                        if let Some(t) = parse_attr(e, "type") {
                            if !t.is_empty() && t != "none" {
                                cur_el.start_arrow = true;
                                if t != "triangle" {
                                    cur_el.start_arrow_type = t;
                                }
                            }
                        }
                        if let Some(w) = parse_attr(e, "w") {
                            if matches!(w.as_str(), "sm" | "med" | "lg") {
                                cur_el.start_arrow_w = w;
                            }
                        }
                        if let Some(l) = parse_attr(e, "len") {
                            if matches!(l.as_str(), "sm" | "med" | "lg") {
                                cur_el.start_arrow_len = l;
                            }
                        }
                    }
                    "a:tailEnd" if in_ln => {
                        if let Some(t) = parse_attr(e, "type") {
                            if !t.is_empty() && t != "none" {
                                cur_el.end_arrow = true;
                                if t != "triangle" {
                                    cur_el.end_arrow_type = t;
                                }
                            }
                        }
                        if let Some(w) = parse_attr(e, "w") {
                            if matches!(w.as_str(), "sm" | "med" | "lg") {
                                cur_el.end_arrow_w = w;
                            }
                        }
                        if let Some(l) = parse_attr(e, "len") {
                            if matches!(l.as_str(), "sm" | "med" | "lg") {
                                cur_el.end_arrow_len = l;
                            }
                        }
                    }
                    "a:tblPr" if in_tbl => {
                        if parse_attr(e, "lastRow").as_deref() == Some("1") {
                            cur_el.table_last_row = true;
                        }
                        if parse_attr(e, "firstCol").as_deref() == Some("1") {
                            cur_el.table_first_col = true;
                        }
                        if parse_attr(e, "lastCol").as_deref() == Some("1") {
                            cur_el.table_last_col = true;
                        }
                        if parse_attr(e, "bandCol").as_deref() == Some("1") {
                            cur_el.table_band_col = true;
                        }
                    }
                    "a:pt" if in_cust_geom && !cust_cmd_op.is_empty() => {
                        if let (Some(px), Some(py)) = (
                            parse_attr(e, "x").and_then(|s| s.parse::<f64>().ok()),
                            parse_attr(e, "y").and_then(|s| s.parse::<f64>().ok()),
                        ) {
                            let nx = ((px / cust_path_w) * 10000.0).round() / 10000.0;
                            let ny = ((py / cust_path_h) * 10000.0).round() / 10000.0;
                            cust_cmd_pts.push([nx, ny]);
                        }
                    }
                    "a:close" if in_cust_geom => {
                        cur_el.custom_path.push(PptPathCmd {
                            op: "Z".into(),
                            pts: Vec::new(),
                        });
                    }
                    "a:arcTo" if in_cust_geom => {
                        if let (Some(wr), Some(hr), Some(sa), Some(sw)) = (
                            parse_attr(e, "wR").and_then(|s| s.parse::<f64>().ok()),
                            parse_attr(e, "hR").and_then(|s| s.parse::<f64>().ok()),
                            parse_attr(e, "stAng").and_then(|s| s.parse::<f64>().ok()),
                            parse_attr(e, "swAng").and_then(|s| s.parse::<f64>().ok()),
                        ) {
                            let nwr = ((wr / cust_path_w) * 10000.0).round() / 10000.0;
                            let nhr = ((hr / cust_path_h) * 10000.0).round() / 10000.0;
                            let st_deg = ((sa / 60000.0) * 100.0).round() / 100.0;
                            let sw_deg = ((sw / 60000.0) * 100.0).round() / 100.0;
                            cur_el.custom_path.push(PptPathCmd {
                                op: "A".into(),
                                pts: vec![[nwr, nhr], [st_deg, sw_deg]],
                            });
                        }
                    }
                    "a:hlinkMouseOver" if in_rpr => {
                        if let Some(rid) = parse_attr(e, "id") {
                            if let Some(tgt) = slide_rels.get(&rid) {
                                if !tgt.is_empty() {
                                    cur_el.text_hover_url = tgt.clone();
                                }
                            }
                        }
                    }
                    "a:alpha" if in_sp_pr && !in_ln && !in_effect_lst => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.fill_opacity = (v / 100000.0).clamp(0.05, 1.0);
                        }
                    }
                    "a:alpha"
                        if in_rpr && !in_rpr_ln && !in_rpr_effect_lst && !in_rpr_highlight =>
                    {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.text_opacity = (v / 100000.0).clamp(0.05, 1.0);
                        }
                    }
                    "a:bodyPr" if in_sp => {
                        if parse_attr(e, "wrap").as_deref() == Some("none") {
                            cur_el.text_no_wrap = true;
                        }
                        if parse_attr(e, "upright").as_deref() == Some("1") {
                            cur_el.text_upright = true;
                        }
                        if parse_attr(e, "anchorCtr").as_deref() == Some("1") {
                            cur_el.text_anchor_ctr = true;
                        }
                        if let Some(rot) = parse_attr(e, "rot").and_then(|v| v.parse::<f64>().ok())
                        {
                            if rot.abs() > 1.0 {
                                cur_el.text_body_rot_deg = (rot / 60000.0 * 100.0).round() / 100.0;
                            }
                        }
                        if parse_attr(e, "compatLnSpc").as_deref() == Some("1") {
                            cur_el.text_compat_ln_spc = true;
                        }
                        if parse_attr(e, "forceAA").as_deref() == Some("1") {
                            cur_el.text_force_aa = true;
                        }
                        if parse_attr(e, "fromWordArt").as_deref() == Some("1") {
                            cur_el.text_from_wordart = true;
                        }
                        if let Some(vt) = parse_attr(e, "vert") {
                            if matches!(vt.as_str(), "vert" | "vert270" | "eaVert") {
                                cur_el.text_vertical = vt;
                            }
                        }
                        if let Some(an) = parse_attr(e, "anchor") {
                            cur_el.vertical_align = match an.as_str() {
                                "ctr" => "middle".into(),
                                "b" => "bottom".into(),
                                "t" => "top".into(),
                                _ => cur_el.vertical_align.clone(),
                            };
                        }
                        if let Some(nc) = parse_attr(e, "numCol").and_then(|v| v.parse::<u8>().ok())
                        {
                            cur_el.text_columns = nc.clamp(1, 3);
                        }
                        if let Some(v) = parse_attr(e, "lIns").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.margin_left_pt = (v / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                        if let Some(v) = parse_attr(e, "rIns").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.margin_right_pt = (v / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                        if let Some(v) = parse_attr(e, "tIns").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.margin_top_pt = (v / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                        if let Some(v) = parse_attr(e, "bIns").and_then(|s| s.parse::<f64>().ok()) {
                            cur_el.margin_bottom_pt = (v / EMU_PER_PT * 10.0).round() / 10.0;
                        }
                    }
                    "a:prstDash" if in_ln => {
                        if let Some(val) = parse_attr(e, "val") {
                            cur_el.stroke_dash = match val.as_str() {
                                "sysDot" | "dot" => "dot".into(),
                                "solid" => String::new(),
                                _ => "dash".into(),
                            };
                        }
                    }
                    "a:blip" if in_bu_blip => {
                        if let Some(rid) = parse_attr(e, "embed") {
                            if let Some(target) = slide_rels.get(&rid) {
                                let fname = Path::new(target)
                                    .file_name()
                                    .and_then(|n| n.to_str())
                                    .unwrap_or("image.png")
                                    .to_string();
                                cur_el.bullet_image_name = fname;
                            }
                        }
                    }
                    "a:blip" if in_sp_blip_fill => {
                        if let Some(rid) = parse_attr(e, "embed") {
                            if let Some(target) = slide_rels.get(&rid) {
                                let fname = Path::new(target)
                                    .file_name()
                                    .and_then(|n| n.to_str())
                                    .unwrap_or("image.png")
                                    .to_string();
                                cur_el.fill_image_name = fname;
                            }
                        }
                    }
                    "a:blip" if in_pic => {
                        if let Some(rid) = parse_attr(e, "embed") {
                            if let Some(target) = slide_rels.get(&rid) {
                                let fname = Path::new(target)
                                    .file_name()
                                    .and_then(|n| n.to_str())
                                    .unwrap_or("image.png")
                                    .to_string();
                                cur_el.image_name = fname;
                            }
                        }
                    }
                    "a:rPr" if in_tc => {
                        if let Some(bv) = parse_attr(e, "b") {
                            tc_bold = Some(bv == "1" || bv.eq_ignore_ascii_case("true"));
                        }
                        if let Some(v) = parse_attr(e, "sz").and_then(|v| v.parse::<f64>().ok()) {
                            tc_size_pt = v / 100.0;
                        }
                    }
                    "a:pPr" if in_tc => {
                        if let Some(al) = parse_attr(e, "algn") {
                            tc_align = match al.as_str() {
                                "ctr" => "center".into(),
                                "r" => "right".into(),
                                "l" => "left".into(),
                                _ => String::new(),
                            };
                        }
                    }
                    "a:rPr" if in_sp => {
                        if let Some(sz) = parse_attr(e, "sz").and_then(|v| v.parse::<f64>().ok()) {
                            cur_el.font_size_pt = sz / 100.0;
                        }
                        if parse_attr(e, "b").as_deref() == Some("1") {
                            cur_el.bold = true;
                        }
                        if parse_attr(e, "i").as_deref() == Some("1") {
                            cur_el.italic = true;
                        }
                        if let Some(u) = parse_attr(e, "u") {
                            if !u.is_empty() && u != "none" {
                                cur_el.underline = true;
                                if u != "sng" {
                                    cur_el.underline_style = u;
                                }
                            }
                        }
                        if let Some(st) = parse_attr(e, "strike") {
                            if st == "dblStrike" {
                                cur_el.double_strike = true;
                                cur_el.strike = true;
                            } else if !st.is_empty() && st != "noStrike" {
                                cur_el.strike = true;
                            }
                        }
                        match parse_attr(e, "cap").as_deref() {
                            Some("all") => cur_el.all_caps = true,
                            Some("small") => cur_el.small_caps = true,
                            _ => {}
                        }
                        if let Some(bl) =
                            parse_attr(e, "baseline").and_then(|v| v.parse::<f64>().ok())
                        {
                            let pct = (bl / 1000.0).round().clamp(-100.0, 100.0) as i32;
                            if pct != 0 {
                                cur_el.text_baseline_pct = pct;
                            }
                        }
                        if let Some(spc) = parse_attr(e, "spc").and_then(|v| v.parse::<f64>().ok())
                        {
                            cur_el.char_spacing_pt = (spc / 100.0).clamp(-20.0, 100.0);
                        }
                        if let Some(kn) = parse_attr(e, "kern").and_then(|v| v.parse::<f64>().ok())
                        {
                            if kn > 0.0 {
                                cur_el.kern_pt = (kn / 100.0 * 100.0).round() / 100.0;
                            }
                        }
                    }
                    "p:transition" if !in_mc_fallback => {
                        if let Some(spd) = parse_attr(e, "spd") {
                            slide.transition_ms = match spd.as_str() {
                                "slow" => 1000,
                                "fast" => 250,
                                _ => 500,
                            };
                        }
                        if let Some(dur) = parse_attr(e, "dur").and_then(|v| v.parse::<u32>().ok())
                        {
                            if dur > 0 {
                                slide.transition_duration_ms = dur;
                            }
                        }
                        if let Some(adv) =
                            parse_attr(e, "advTm").and_then(|v| v.parse::<u32>().ok())
                        {
                            slide.advance_after_ms = adv;
                        }
                        if parse_attr(e, "advClick").as_deref() == Some("0") {
                            slide.disable_advance_on_click = true;
                        }
                    }
                    "p:fade" if !in_mc_fallback => slide.transition = "fade".into(),
                    "p:push" if !in_mc_fallback => {
                        slide.transition = "push".into();
                        if let Some(d) = parse_attr(e, "dir") {
                            if matches!(d.as_str(), "l" | "r" | "u" | "d") {
                                slide.transition_dir = d;
                            }
                        }
                    }
                    "p:wipe" if !in_mc_fallback => {
                        slide.transition = "wipe".into();
                        if let Some(d) = parse_attr(e, "dir") {
                            if matches!(d.as_str(), "l" | "r" | "u" | "d") {
                                slide.transition_dir = d;
                            }
                        }
                    }
                    "p:split" if !in_mc_fallback => slide.transition = "split".into(),
                    "p:cut" if !in_mc_fallback => slide.transition = "cut".into(),
                    "p:wheel" if !in_mc_fallback => slide.transition = "wheel".into(),
                    "p:zoom" if !in_mc_fallback => {
                        slide.transition = "zoom".into();
                        if let Some(d) = parse_attr(e, "dir") {
                            if matches!(d.as_str(), "in" | "out") {
                                slide.transition_dir = d;
                            }
                        }
                    }
                    "p159:morph" if !in_mc_fallback => slide.transition = "morph".into(),
                    "p:blinds" if !in_mc_fallback => slide.transition = "blinds".into(),
                    "p:checker" if !in_mc_fallback => slide.transition = "checker".into(),
                    "p:dissolve" if !in_mc_fallback => slide.transition = "dissolve".into(),
                    "p:comb" if !in_mc_fallback => slide.transition = "comb".into(),
                    "p:strips" if !in_mc_fallback => slide.transition = "strips".into(),
                    "p:cover" if !in_mc_fallback => slide.transition = "cover".into(),
                    "p:pull" if !in_mc_fallback => slide.transition = "pull".into(),
                    "p:plus" if !in_mc_fallback => slide.transition = "plus".into(),
                    "p:diamond" if !in_mc_fallback => slide.transition = "diamond".into(),
                    "p:circle" if !in_mc_fallback => slide.transition = "circle".into(),
                    "p:wedge" if !in_mc_fallback => slide.transition = "wedge".into(),
                    "p:newsflash" if !in_mc_fallback => slide.transition = "newsflash".into(),
                    "p:randomBar" if !in_mc_fallback => slide.transition = "random_bar".into(),
                    "p14:vortex" if !in_mc_fallback => slide.transition = "vortex".into(),
                    "p14:cube" if !in_mc_fallback => slide.transition = "cube".into(),
                    "p14:doors" if !in_mc_fallback => slide.transition = "doors".into(),
                    "p14:ripple" if !in_mc_fallback => slide.transition = "ripple".into(),
                    "p14:honeycomb" if !in_mc_fallback => slide.transition = "honeycomb".into(),
                    "p14:glitter" if !in_mc_fallback => slide.transition = "glitter".into(),
                    "p14:gallery" if !in_mc_fallback => slide.transition = "gallery".into(),
                    "p:snd" if !in_mc_fallback => {
                        let resolved = parse_attr(e, "embed")
                            .and_then(|rid| slide_rels.get(&rid))
                            .and_then(|tgt| tgt.rsplit('/').next())
                            .map(|s| s.to_string())
                            .or_else(|| parse_attr(e, "name"))
                            .unwrap_or_default();
                        if !resolved.trim().is_empty() {
                            slide.transition_sound_name = resolved;
                        }
                    }
                    "a:stCxn" if in_sp => {
                        if let Some(cid) = parse_attr(e, "id") {
                            cur_el.start_conn_id = cid;
                        }
                        if let Some(idx) = parse_attr(e, "idx").and_then(|v| v.parse::<u32>().ok())
                        {
                            cur_el.start_conn_idx = idx;
                        }
                    }
                    "a:endCxn" if in_sp => {
                        if let Some(cid) = parse_attr(e, "id") {
                            cur_el.end_conn_id = cid;
                        }
                        if let Some(idx) = parse_attr(e, "idx").and_then(|v| v.parse::<u32>().ok())
                        {
                            cur_el.end_conn_idx = idx;
                        }
                    }
                    "c:chart" if in_gf => {
                        if let Some(rid) = parse_attr(e, "id") {
                            if let Some(cdata) = charts_by_rid.get(&rid) {
                                cur_el.kind = "chart".into();
                                if cur_el.id.starts_with("tbl") {
                                    cur_el.id = format!("cht{}", &cur_el.id[3..]);
                                }
                                cur_el.chart = Some(cdata.clone());
                            }
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::End(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                match tag {
                    "a:gradFill" if in_bg => {
                        if !grad_stops.is_empty() {
                            slide.bg_color = grad_stops[0].clone();
                            if grad_stops.len() >= 2 {
                                slide.bg_gradient_end = grad_stops[grad_stops.len() - 1].clone();
                            }
                        }
                        in_grad_fill = false;
                    }
                    "a:gradFill" if in_sp_pr && in_sp_grad_fill => {
                        if !sp_grad_stops.is_empty() {
                            sp_grad_stops.sort_by_key(|(pos, _)| *pos);
                            cur_el.fill_color = sp_grad_stops[0].1.clone();
                            if sp_grad_stops.len() >= 3 {
                                let mid = &sp_grad_stops[1];
                                cur_el.fill_gradient_mid_color = mid.1.clone();
                                cur_el.fill_gradient_mid_pos =
                                    ((mid.0 as f64) / 100000.0).clamp(0.05, 0.95);
                            }
                            if sp_grad_stops.len() >= 2 {
                                cur_el.fill_gradient_end =
                                    sp_grad_stops[sp_grad_stops.len() - 1].1.clone();
                            }
                        }
                        in_sp_grad_fill = false;
                    }
                    "a:extrusionClr" => in_extrusion_clr = false,
                    "a:contourClr" => in_contour_clr = false,
                    "a:fgClr" if in_bg && in_patt_fill => in_patt_fg = false,
                    "a:bgClr" if in_bg && in_patt_fill => in_patt_bg = false,
                    "a:pattFill" if in_bg => {
                        in_patt_fill = false;
                        in_patt_fg = false;
                        in_patt_bg = false;
                    }
                    "a:fgClr" if in_sp_pr && in_sp_patt_fill => in_sp_patt_fg = false,
                    "a:bgClr" if in_sp_pr && in_sp_patt_fill => in_sp_patt_bg = false,
                    "a:pattFill" if in_sp_pr => {
                        in_sp_patt_fill = false;
                        in_sp_patt_fg = false;
                        in_sp_patt_bg = false;
                    }
                    "p:bg" => {
                        in_bg = false;
                        in_grad_fill = false;
                        in_patt_fill = false;
                        in_patt_fg = false;
                        in_patt_bg = false;
                    }
                    "p:cNvPr" => in_cnv_pr = false,
                    "a:lnSpc" => in_ln_spc = false,
                    "a:spcBef" => in_spc_bef = false,
                    "a:spcAft" => in_spc_aft = false,
                    "a:ln" => {
                        in_ln = false;
                        in_rpr_ln = false;
                        in_cust_dash = false;
                    }
                    "a:custDash" => in_cust_dash = false,
                    "a:clrFrom" => in_clr_from = false,
                    "a:clrTo" => in_clr_to = false,
                    "a:clrChange" => {
                        if !clr_change_from.is_empty() {
                            if clr_change_to_alpha_zero || clr_change_to.is_empty() {
                                cur_el.img_transparent_color = clr_change_from.clone();
                            } else {
                                cur_el.img_clr_repl_from = clr_change_from.clone();
                                cur_el.img_clr_repl_to = clr_change_to.clone();
                            }
                        }
                        in_clr_change = false;
                        in_clr_from = false;
                        in_clr_to = false;
                        clr_change_from.clear();
                        clr_change_to.clear();
                        clr_change_to_alpha_zero = false;
                    }
                    "a:duotone" => {
                        if duotone_colors.len() >= 2 {
                            cur_el.img_duotone_dark = duotone_colors[0].clone();
                            cur_el.img_duotone_light = duotone_colors[1].clone();
                        }
                        in_duotone = false;
                        duotone_colors.clear();
                    }
                    "a:scene3d" => in_scene3d = false,
                    "mc:Fallback" => in_mc_fallback = false,
                    "a:blip" => {
                        in_blip = false;
                        in_clr_change = false;
                        in_clr_from = false;
                        in_duotone = false;
                        duotone_colors.clear();
                    }
                    "a:buClr" => in_bu_clr = false,
                    "a:buBlip" => in_bu_blip = false,
                    "a:avLst" => in_av_lst = false,
                    "a:effectLst" => {
                        in_effect_lst = false;
                        in_glow = false;
                        in_rpr_effect_lst = false;
                        in_rpr_glow = false;
                    }
                    "a:glow" => {
                        in_glow = false;
                        in_rpr_glow = false;
                    }
                    "a:highlight" => in_rpr_highlight = false,
                    "a:tabLst" => in_tab_lst = false,
                    "a:pPr" => in_tab_lst = false,
                    "a:rPr" => {
                        in_rpr = false;
                        in_rpr_ln = false;
                        in_rpr_effect_lst = false;
                        in_rpr_glow = false;
                        in_rpr_highlight = false;
                        in_tc_rpr = false;
                    }
                    "a:blipFill" => in_sp_blip_fill = false,
                    "p:animScale" => in_anim_scale = false,
                    "p:animClr" => {
                        in_anim_clr = false;
                        in_anim_clr_to = false;
                    }
                    "p:to" if in_anim_clr => in_anim_clr_to = false,
                    "p:spPr" => {
                        in_sp_pr = false;
                        in_sp_patt_fill = false;
                        in_sp_patt_fg = false;
                        in_sp_patt_bg = false;
                        in_sp_blip_fill = false;
                        in_av_lst = false;
                        in_effect_lst = false;
                        in_sp_grad_fill = false;
                    }
                    "a:t" => in_t = false,
                    "a:tableStyleId" => in_tbl_style_id = false,
                    "a:moveTo" | "a:lnTo" | "a:cubicBezTo" | "a:quadBezTo" if in_cust_geom => {
                        if !cust_cmd_op.is_empty() && !cust_cmd_pts.is_empty() {
                            cur_el.custom_path.push(PptPathCmd {
                                op: std::mem::take(&mut cust_cmd_op),
                                pts: std::mem::take(&mut cust_cmd_pts),
                            });
                        } else {
                            cust_cmd_op.clear();
                            cust_cmd_pts.clear();
                        }
                    }
                    "a:custGeom" => {
                        in_cust_geom = false;
                        cust_cmd_op.clear();
                        cust_cmd_pts.clear();
                    }
                    "a:p" if in_tc => tc_text.push('\n'),
                    "a:p" if in_sp => {
                        let mut line = std::mem::take(&mut cur_line);
                        if cur_p_bullet
                            && !cur_p_numbered
                            && cur_el.bullet_char.is_empty()
                            && cur_el.bullet_image_name.is_empty()
                            && !line.trim().is_empty()
                            && !line.starts_with("• ")
                        {
                            line = format!("• {line}");
                        }
                        cur_p_bullet = false;
                        cur_p_numbered = false;
                        para_lines.push(line);
                    }
                    "p:sp" | "p:cxnSp" => {
                        if cur_el.paint.is_some() {
                            cur_el.paint_for = vec![
                                cur_el.fill_color.clone(),
                                cur_el.fill_gradient_end.clone(),
                                cur_el.fill_image_name.clone(),
                                cur_el.fill_pattern.clone(),
                            ];
                        }
                        let line = cur_el.font_size_pt * 1.2;
                        let space =
                            |pct: f64| (pct * line * 100.0).round().clamp(0.0, 7200.0) / 100.0;
                        if spc_bef_pct > 0.0 {
                            cur_el.space_before_pt = space(std::mem::take(&mut spc_bef_pct));
                        }
                        if spc_aft_pct > 0.0 {
                            cur_el.space_after_pt = space(std::mem::take(&mut spc_aft_pct));
                        }
                        let joined = para_lines.join("\n").trim_end_matches('\n').to_string();
                        if cur_ph_type == "sldNum" {
                            slide.show_slide_number = true;
                        } else if cur_ph_type == "ftr" {
                            if !joined.trim().is_empty() {
                                slide.footer_text = joined.trim().to_string();
                            }
                        } else if cur_ph_type == "dt" {
                            if !joined.trim().is_empty() {
                                slide.date_text = joined.trim().to_string();
                            }
                        } else {
                            cur_el.text = joined;
                            let painted =
                                !cur_el.fill_color.is_empty() || !cur_el.stroke_color.is_empty();
                            if cur_el.kind == "textbox"
                                && !is_text_box
                                && cur_ph_type.is_empty()
                                && painted
                            {
                                cur_el.kind = "rect".into();
                            }
                            if cur_el.kind == "rect"
                                && cur_el.fill_color.is_empty()
                                && cur_el.stroke_color.is_empty()
                                && cur_el.fill_image_name.is_empty()
                            {
                                cur_el.kind = "textbox".into();
                            }
                            if !cur_ph_type.is_empty() {
                                cur_el.placeholder = cur_ph_type.clone();
                            }
                            cur_el.keep_text();
                            slide.elements.push(std::mem::take(&mut cur_el));
                            el_spids.push(std::mem::take(&mut cur_spid));
                        }
                        cur_ph_type.clear();
                        in_ln_spc = false;
                        in_spc_bef = false;
                        in_spc_aft = false;
                        in_rpr = false;
                        in_rpr_ln = false;
                        in_rpr_effect_lst = false;
                        in_rpr_glow = false;
                        in_rpr_highlight = false;
                        in_tab_lst = false;
                        in_sp = false;
                    }
                    "p:pic" => {
                        slide.elements.push(std::mem::take(&mut cur_el));
                        el_spids.push(std::mem::take(&mut cur_spid));
                        in_pic = false;
                    }
                    "a:lnL" | "a:lnR" | "a:lnT" | "a:lnB" | "a:lnTlToBr" | "a:lnBlToTr"
                        if in_tc_pr =>
                    {
                        in_tc_ln = false;
                        tc_diag_mode = 0;
                    }
                    "a:tcPr" if in_tc => {
                        in_tc_pr = false;
                        in_tc_ln = false;
                        tc_diag_mode = 0;
                    }
                    "a:tc" if in_tbl => {
                        let r_idx = cur_tbl_rows.len();
                        let c_idx = cur_tbl_row.len();
                        let def_fill = if r_idx == 0 {
                            "#C43E1C"
                        } else if r_idx % 2 == 1 {
                            "#F8FAFC"
                        } else {
                            "#FFFFFF"
                        };
                        let def_txt = if r_idx == 0 { "#FFFFFF" } else { "#1F1F1F" };
                        let custom_fill =
                            !tc_fill.is_empty() && !tc_fill.eq_ignore_ascii_case(def_fill);
                        let custom_txt = !tc_text_color.is_empty()
                            && !tc_text_color.eq_ignore_ascii_case(def_txt);
                        let custom_bold = tc_bold.is_some() && tc_bold != Some(r_idx == 0);
                        let custom_align = !tc_align.is_empty();
                        let custom_diag = !tc_diag_down.is_empty() || !tc_diag_up.is_empty();
                        if tc_fill.is_empty() && !tc_covered && !cur_el.table_style_id.is_empty() {
                            cur_el.table_look_from_style = true;
                        }
                        // Cells written by this app have 14 pt, other files default to 18 pt
                        let custom_size = tc_size_pt > 0.0 && tc_size_pt != 14.0;
                        if custom_fill
                            || custom_txt
                            || custom_bold
                            || custom_align
                            || custom_diag
                            || custom_size
                        {
                            cur_el.table_cell_styles.push(PptTableCellStyle {
                                row: r_idx,
                                col: c_idx,
                                fill_color: if custom_fill {
                                    std::mem::take(&mut tc_fill)
                                } else {
                                    String::new()
                                },
                                text_color: if custom_txt {
                                    std::mem::take(&mut tc_text_color)
                                } else {
                                    String::new()
                                },
                                bold: if custom_bold { tc_bold } else { None },
                                align: std::mem::take(&mut tc_align),
                                diag_down_color: std::mem::take(&mut tc_diag_down),
                                diag_up_color: std::mem::take(&mut tc_diag_up),
                                diag_width_pt: if custom_diag { tc_diag_w_pt } else { 0.0 },
                                font_size_pt: if custom_size { tc_size_pt } else { 0.0 },
                            });
                        }
                        cur_tbl_row.push(tc_text.trim().to_string());
                        in_tc = false;
                        in_tc_pr = false;
                        in_tc_ln = false;
                        tc_diag_mode = 0;
                        in_tc_rpr = false;
                    }
                    "a:tr" if in_tbl => cur_tbl_rows.push(std::mem::take(&mut cur_tbl_row)),
                    "a:tbl" => {
                        cur_el.table_rows = std::mem::take(&mut cur_tbl_rows);
                        // PowerPoint does not keep the frame up to date with the columns
                        let width: f64 = cur_el.table_col_widths_pt.iter().sum();
                        if width > 0.0 {
                            cur_el.w_pt = width;
                        }
                        slide.elements.push(std::mem::take(&mut cur_el));
                        el_spids.push(std::mem::take(&mut cur_spid));
                        in_tbl = false;
                    }
                    "p:graphicFrame" => {
                        if in_gf && cur_el.kind == "chart" && cur_el.chart.is_some() {
                            slide.elements.push(std::mem::take(&mut cur_el));
                            el_spids.push(std::mem::take(&mut cur_spid));
                        }
                        in_gf = false;
                    }
                    "a:prstShdw" => in_prst_shdw = false,
                    "p:cmd" => in_play_cmd = false,
                    "p:cMediaNode" => in_media_node = false,
                    "p:timing" => {
                        in_timing = false;
                        in_main_seq = false;
                        in_interactive_seq = false;
                        in_play_cmd = false;
                        in_media_node = false;
                        cur_preset_anim.clear();
                        cur_preset_repeat = 0;
                        cur_preset_autorev = false;
                    }
                    _ => {}
                }
            }
            Ok(Event::Text(ref t)) => {
                if in_tbl_style_id {
                    cur_el.table_style_id.push_str(t.as_ref().trim());
                } else if in_t {
                    if in_tc {
                        tc_text.push_str(t.as_ref());
                    } else if in_sp {
                        cur_line.push_str(t.as_ref());
                    }
                }
            }
            Ok(Event::Eof) => break,
            Err(e) => return Err(format!("XML parse error at {}: {e}", r.error_position())),
            _ => {}
        }
    }
    let spid_to_elid: HashMap<String, String> = slide
        .elements
        .iter()
        .zip(el_spids.iter())
        .filter(|(_, spid)| !spid.is_empty())
        .map(|(el, spid)| (spid.clone(), el.id.clone()))
        .collect();
    for (el, spid) in slide.elements.iter_mut().zip(el_spids.iter()) {
        el.source_id = spid.clone();
        if !el.start_conn_id.is_empty() {
            if let Some(mapped) = spid_to_elid.get(&el.start_conn_id) {
                el.start_conn_id = mapped.clone();
            }
        }
        if !el.end_conn_id.is_empty() {
            if let Some(mapped) = spid_to_elid.get(&el.end_conn_id) {
                el.end_conn_id = mapped.clone();
            }
        }
        if el.kind == "audio" {
            if let Some(&vol) = audio_media_vols.get(spid) {
                el.audio_volume_pct = vol;
            }
            if audio_auto_spids.get(spid).copied().unwrap_or(false) {
                el.audio_auto_play = true;
            }
        }
        if let Some(pa) = timing_anims.get(spid) {
            if el.animation.is_empty() {
                el.animation = pa.anim.clone();
            }
            if pa.repeat >= 2 {
                el.animation_repeat_count = pa.repeat;
            }
            if pa.autorev {
                el.animation_auto_reverse = true;
            }
            if el.animation_motion_path.is_empty() && !pa.motion_path.is_empty() {
                el.animation_motion_path = pa.motion_path.clone();
            }
            if el.animation_color.is_empty() && !pa.color.is_empty() {
                el.animation_color = pa.color.clone();
            }
            if el.animation_scale_pct <= 0.0 && pa.scale_pct > 0.0 {
                el.animation_scale_pct = pa.scale_pct;
            }
            if el.animation_spin_deg.abs() < 0.01 && pa.spin_deg.abs() > 0.01 {
                el.animation_spin_deg = pa.spin_deg;
            }
        }
    }
    Ok(slide)
}

pub fn read_pptx_bytes(bytes: &[u8]) -> Result<PptDeckModel, String> {
    let mut archive =
        ZipArchive::new(Cursor::new(bytes)).map_err(|e| format!("Invalid PPTX zip: {e}"))?;
    if archive.by_name("ppt/presentation.xml").is_err() {
        return Err("The file is not a PowerPoint presentation".into());
    }
    let mut deck = PptDeckModel {
        slides: Vec::new(),
        ..Default::default()
    };
    if let Some(cxml) = read_zip_text(&mut archive, "docProps/core.xml") {
        let cp = parse_ppt_core_props(&cxml);
        deck.doc_title = cp.title;
        deck.doc_author = cp.author;
        deck.doc_subject = cp.subject;
        deck.doc_category = cp.category;
        deck.doc_keywords = cp.keywords;
        deck.doc_description = cp.description;
        deck.doc_status = cp.status;
        deck.doc_last_modified_by = cp.last_modified_by;
        deck.doc_revision = cp.revision;
        deck.doc_created_utc = cp.created_utc;
        deck.doc_modified_utc = cp.modified_utc;
    }
    if let Some(axml) = read_zip_text(&mut archive, "docProps/app.xml") {
        let mut ar = Reader::from_str(&axml);
        let mut cur_tag = String::new();
        let mut cur_txt = String::new();
        loop {
            match ar.read_event() {
                Ok(Event::Start(ref e)) => {
                    let qn = e.name();
                    let raw: &str = qn.as_ref();
                    cur_tag = raw.rsplit(':').next().unwrap_or(raw).to_string();
                    cur_txt.clear();
                }
                Ok(Event::Text(ref t)) => {
                    cur_txt.push_str(t.as_ref());
                }
                Ok(Event::End(ref e)) => {
                    let qn = e.name();
                    let raw: &str = qn.as_ref();
                    let lname = raw.rsplit(':').next().unwrap_or(raw);
                    if lname == cur_tag && !cur_txt.trim().is_empty() {
                        match lname {
                            "PresentationFormat" => {
                                deck.presentation_format = cur_txt.trim().to_string()
                            }
                            "Manager" => deck.doc_manager = cur_txt.trim().to_string(),
                            "Company" => deck.doc_company = cur_txt.trim().to_string(),
                            "HyperlinkBase" => deck.doc_hyperlink_base = cur_txt.trim().to_string(),
                            _ => {}
                        }
                    }
                    cur_tag.clear();
                    cur_txt.clear();
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
    }
    if let Some(cust_xml) = read_zip_text(&mut archive, "docProps/custom.xml") {
        let mut r_cp = Reader::from_str(&cust_xml);
        let mut cur_prop_name = String::new();
        let mut in_vt = false;
        let mut cur_vt_val = String::new();
        loop {
            match r_cp.read_event() {
                Ok(Event::Start(ref e)) => {
                    let qn = e.name();
                    let tag: &str = qn.as_ref();
                    if tag == "property" || tag.ends_with(":property") {
                        cur_prop_name = parse_attr(e, "name").unwrap_or_default();
                    } else if tag.starts_with("vt:") {
                        in_vt = true;
                        cur_vt_val.clear();
                    }
                }
                Ok(Event::Text(ref t)) if in_vt => {
                    cur_vt_val.push_str(t.as_ref());
                }
                Ok(Event::End(ref e)) => {
                    let qn = e.name();
                    let tag: &str = qn.as_ref();
                    if tag.starts_with("vt:") {
                        in_vt = false;
                        if !cur_prop_name.is_empty() {
                            deck.custom_props
                                .insert(cur_prop_name.clone(), cur_vt_val.clone());
                        }
                    } else if tag == "property" || tag.ends_with(":property") {
                        cur_prop_name.clear();
                    }
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
    }
    if let Some(ppxml) = read_zip_text(&mut archive, "ppt/presProps.xml") {
        let pp = parse_pres_props_flags(&ppxml);
        deck.slideshow_loop = pp.is_loop;
        deck.show_without_animation = pp.no_anim;
        if !pp.show_type.is_empty() && pp.show_type != "speaker" {
            deck.slideshow_type = pp.show_type;
        }
        deck.slideshow_kiosk_restart_ms = pp.kiosk_restart_ms;
        deck.slideshow_manual_advance = pp.manual_advance;
        deck.slideshow_no_narration = pp.no_narration;
        deck.slideshow_range_start = pp.range_start;
        deck.slideshow_range_end = pp.range_end;
        deck.slideshow_pen_color = pp.pen_color;
    }
    if let Some(vpxml) = read_zip_text(&mut archive, "ppt/viewProps.xml") {
        let mut vr = Reader::from_str(&vpxml);
        let mut in_sld_view = false;
        loop {
            match vr.read_event() {
                Ok(Event::Start(ref e)) => {
                    let qn = e.name();
                    match qn.as_ref() {
                        "p:viewPr" => {
                            if let Some(lv) = parse_attr(e, "lastView") {
                                if !lv.trim().is_empty() {
                                    deck.view_last_view = lv.trim().to_string();
                                }
                            }
                            if let Some(sc) = parse_attr(e, "showComments") {
                                match sc.trim() {
                                    "0" | "false" => deck.view_show_comments = Some(false),
                                    "1" | "true" => deck.view_show_comments = Some(true),
                                    _ => {}
                                }
                            }
                        }
                        "p:slideViewPr" => in_sld_view = true,
                        _ => {}
                    }
                }
                Ok(Event::Empty(ref e)) => {
                    let qn = e.name();
                    match qn.as_ref() {
                        "a:sx" if in_sld_view => {
                            let n = parse_attr(e, "n")
                                .and_then(|s| s.parse::<f64>().ok())
                                .unwrap_or(0.0);
                            let d = parse_attr(e, "d")
                                .and_then(|s| s.parse::<f64>().ok())
                                .unwrap_or(100.0);
                            if n > 0.0 && d > 0.0 {
                                let pct = ((n / d) * 100.0).round() as u32;
                                if (10..=400).contains(&pct) {
                                    deck.view_zoom_pct = pct;
                                }
                            }
                        }
                        "p:gridSpacing" => {
                            if let Some(cx) =
                                parse_attr(e, "cx").and_then(|s| s.parse::<f64>().ok())
                            {
                                if cx > 0.0 && (cx - 76200.0).abs() > 10.0 {
                                    deck.grid_spacing_pt =
                                        (cx / EMU_PER_PT * 100.0).round() / 100.0;
                                }
                            }
                        }
                        _ => {}
                    }
                }
                Ok(Event::End(ref e)) => {
                    if e.name().as_ref() == "p:slideViewPr" {
                        in_sld_view = false;
                    }
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
    }
    if let Ok(mut tf) = archive.by_name("docProps/thumbnail.jpeg") {
        let mut raw = Vec::new();
        if tf.read_to_end(&mut raw).is_ok() && !raw.is_empty() {
            deck.thumbnail_b64 = B64.encode(raw);
        }
    }
    if let Some(txml) = read_zip_text(&mut archive, "ppt/theme/theme1.xml") {
        let acc = parse_theme_accent1(&txml);
        if !acc.is_empty() {
            deck.theme_accent = acc;
        }
    }

    let mut sld_id_order: Vec<String> = Vec::new();
    let mut sld_rid_to_idx: HashMap<String, usize> = HashMap::new();
    let mut sld_section_by_id: HashMap<String, String> = HashMap::new();
    if let Some(prels_xml) = read_zip_text(&mut archive, "ppt/_rels/presentation.xml.rels") {
        for target in parse_rels(&prels_xml).values() {
            if target.contains("tags/") {
                let norm = target.trim_start_matches("../");
                let full = if norm.starts_with("ppt/") {
                    norm.to_string()
                } else {
                    format!("ppt/{norm}")
                };
                if let Some(txml) = read_zip_text(&mut archive, &full) {
                    deck.tags.extend(parse_tags_xml(&txml));
                }
            }
        }
    }
    if let Some(pres_xml) = read_zip_text(&mut archive, "ppt/presentation.xml") {
        let mut r = Reader::from_str(&pres_xml);
        let mut cur_section_name = String::new();
        let mut cur_cust_show: Option<(String, Vec<String>)> = None;
        let mut raw_cust_shows: Vec<(String, Vec<String>)> = Vec::new();
        let mut cur_guide: Option<PptSlideGuide> = None;
        let mut in_guide_clr = false;
        loop {
            match r.read_event() {
                Ok(Event::Start(ref e)) => {
                    let qn = e.name();
                    let tag: &str = qn.as_ref();
                    if tag == "p:presentation" {
                        if let Some(fsn) =
                            parse_attr(e, "firstSlideNum").and_then(|v| v.parse::<u32>().ok())
                        {
                            if fsn >= 1 {
                                deck.first_slide_num = fsn;
                            }
                        }
                        if parse_attr(e, "saveSubsetFonts").as_deref() == Some("1") {
                            deck.save_subset_fonts = true;
                        }
                        if parse_attr(e, "embedTrueTypeFonts").as_deref() == Some("1") {
                            deck.embed_truetype_fonts = true;
                        }
                        if let Some(acp) = parse_attr(e, "autoCompressPictures") {
                            deck.auto_compress_pictures =
                                Some(acp != "0" && !acp.eq_ignore_ascii_case("false"));
                        }
                        if parse_attr(e, "rtl").as_deref() == Some("1") {
                            deck.rtl = true;
                        }
                        if parse_attr(e, "showSpecialPlsOnTitleSld").as_deref() == Some("0") {
                            deck.hide_special_placeholders_on_title = true;
                        }
                        if parse_attr(e, "removePersonalInfoOnSave").as_deref() == Some("1") {
                            deck.remove_personal_info_on_save = true;
                        }
                    } else if tag == "p:sldSz" {
                        if let Some(w) = parse_attr(e, "cx").and_then(|v| v.parse::<f64>().ok()) {
                            deck.slide_width_pt = w / EMU_PER_PT;
                        }
                        if let Some(h) = parse_attr(e, "cy").and_then(|v| v.parse::<f64>().ok()) {
                            deck.slide_height_pt = h / EMU_PER_PT;
                        }
                    } else if tag == "p:photoAlbum" {
                        if parse_attr(e, "bw").as_deref() == Some("1") {
                            deck.photo_album_bw = true;
                        }
                        if parse_attr(e, "showCaptions").as_deref() == Some("1") {
                            deck.photo_album_show_captions = true;
                        }
                        if let Some(v) = parse_attr(e, "layout") {
                            if !v.trim().is_empty() {
                                deck.photo_album_layout = v.trim().to_string();
                            }
                        }
                        if let Some(v) = parse_attr(e, "frame") {
                            if !v.trim().is_empty() {
                                deck.photo_album_frame = v.trim().to_string();
                            }
                        }
                    } else if tag == "p:modifyVerifier" {
                        if let Some(v) = parse_attr(e, "algorithmName") {
                            deck.modify_verifier_algorithm = v;
                        }
                        if let Some(v) = parse_attr(e, "saltData") {
                            deck.modify_verifier_salt_b64 = v;
                        }
                        if let Some(v) = parse_attr(e, "hashData") {
                            deck.modify_verifier_hash_b64 = v;
                        }
                        if let Some(v) =
                            parse_attr(e, "spinValue").and_then(|s| s.parse::<u32>().ok())
                        {
                            deck.modify_verifier_spin_count = v;
                        }
                    } else if tag == "p14:section" {
                        cur_section_name = parse_attr(e, "name").unwrap_or_default();
                    } else if tag == "p:custShow" {
                        let cname = parse_attr(e, "name").unwrap_or_default();
                        cur_cust_show = Some((cname, Vec::new()));
                    } else if tag == "p:sld" {
                        if let Some((_, ref mut rids)) = cur_cust_show {
                            if let Some(rid) = parse_attr(e, "id") {
                                rids.push(rid);
                            }
                        }
                    } else if tag == "p:sldId" {
                        let idx_now = sld_id_order.len();
                        if let Some(sid) = parse_attr(e, "id") {
                            sld_id_order.push(sid);
                        }
                        if let Some(rid) = parse_attr_exact_or_suffix(e, "r:id") {
                            sld_rid_to_idx.insert(rid, idx_now);
                        }
                    } else if tag == "p14:sldId" && !cur_section_name.is_empty() {
                        if let Some(sid) = parse_attr(e, "id") {
                            sld_section_by_id.insert(sid, cur_section_name.clone());
                        }
                    } else if tag == "p15:guide" {
                        let orient = if parse_attr(e, "orient").as_deref() == Some("horz") {
                            "horz".to_string()
                        } else {
                            "vert".to_string()
                        };
                        let pos_pt = parse_attr(e, "pos")
                            .and_then(|v| v.parse::<f64>().ok())
                            .map(|v| (v / 8.0 * 100.0).round() / 100.0)
                            .unwrap_or(0.0);
                        cur_guide = Some(PptSlideGuide {
                            orient,
                            pos_pt,
                            color: String::new(),
                        });
                    } else if tag == "p15:clr" && cur_guide.is_some() {
                        in_guide_clr = true;
                    } else if tag == "a:srgbClr" && in_guide_clr {
                        if let (Some(ref mut g), Some(val)) =
                            (cur_guide.as_mut(), parse_attr(e, "val"))
                        {
                            let clean = val.trim().trim_start_matches('#');
                            if clean.len() == 6 {
                                g.color = format!("#{}", clean.to_ascii_uppercase());
                            }
                        }
                    }
                }
                Ok(Event::Empty(ref e)) => {
                    let qn = e.name();
                    let tag: &str = qn.as_ref();
                    if tag == "p:presentation" {
                        if let Some(fsn) =
                            parse_attr(e, "firstSlideNum").and_then(|v| v.parse::<u32>().ok())
                        {
                            if fsn >= 1 {
                                deck.first_slide_num = fsn;
                            }
                        }
                        if parse_attr(e, "saveSubsetFonts").as_deref() == Some("1") {
                            deck.save_subset_fonts = true;
                        }
                        if parse_attr(e, "embedTrueTypeFonts").as_deref() == Some("1") {
                            deck.embed_truetype_fonts = true;
                        }
                        if let Some(acp) = parse_attr(e, "autoCompressPictures") {
                            deck.auto_compress_pictures =
                                Some(acp != "0" && !acp.eq_ignore_ascii_case("false"));
                        }
                        if parse_attr(e, "rtl").as_deref() == Some("1") {
                            deck.rtl = true;
                        }
                        if parse_attr(e, "showSpecialPlsOnTitleSld").as_deref() == Some("0") {
                            deck.hide_special_placeholders_on_title = true;
                        }
                        if parse_attr(e, "removePersonalInfoOnSave").as_deref() == Some("1") {
                            deck.remove_personal_info_on_save = true;
                        }
                    } else if tag == "p:sldSz" {
                        if let Some(w) = parse_attr(e, "cx").and_then(|v| v.parse::<f64>().ok()) {
                            deck.slide_width_pt = w / EMU_PER_PT;
                        }
                        if let Some(h) = parse_attr(e, "cy").and_then(|v| v.parse::<f64>().ok()) {
                            deck.slide_height_pt = h / EMU_PER_PT;
                        }
                    } else if tag == "p:photoAlbum" {
                        if parse_attr(e, "bw").as_deref() == Some("1") {
                            deck.photo_album_bw = true;
                        }
                        if parse_attr(e, "showCaptions").as_deref() == Some("1") {
                            deck.photo_album_show_captions = true;
                        }
                        if let Some(v) = parse_attr(e, "layout") {
                            if !v.trim().is_empty() {
                                deck.photo_album_layout = v.trim().to_string();
                            }
                        }
                        if let Some(v) = parse_attr(e, "frame") {
                            if !v.trim().is_empty() {
                                deck.photo_album_frame = v.trim().to_string();
                            }
                        }
                    } else if tag == "p:modifyVerifier" {
                        if let Some(v) = parse_attr(e, "algorithmName") {
                            deck.modify_verifier_algorithm = v;
                        }
                        if let Some(v) = parse_attr(e, "saltData") {
                            deck.modify_verifier_salt_b64 = v;
                        }
                        if let Some(v) = parse_attr(e, "hashData") {
                            deck.modify_verifier_hash_b64 = v;
                        }
                        if let Some(v) =
                            parse_attr(e, "spinValue").and_then(|s| s.parse::<u32>().ok())
                        {
                            deck.modify_verifier_spin_count = v;
                        }
                    } else if tag == "p:sld" {
                        if let Some((_, ref mut rids)) = cur_cust_show {
                            if let Some(rid) = parse_attr_exact_or_suffix(e, "r:id") {
                                rids.push(rid);
                            }
                        }
                    } else if tag == "p:sldId" {
                        let idx_now = sld_id_order.len();
                        if let Some(sid) = parse_attr(e, "id") {
                            sld_id_order.push(sid);
                        }
                        if let Some(rid) = parse_attr_exact_or_suffix(e, "r:id") {
                            sld_rid_to_idx.insert(rid, idx_now);
                        }
                    } else if tag == "p14:sldId" && !cur_section_name.is_empty() {
                        if let Some(sid) = parse_attr(e, "id") {
                            sld_section_by_id.insert(sid, cur_section_name.clone());
                        }
                    } else if tag == "p15:guide" {
                        let orient = if parse_attr(e, "orient").as_deref() == Some("horz") {
                            "horz".to_string()
                        } else {
                            "vert".to_string()
                        };
                        let pos_pt = parse_attr(e, "pos")
                            .and_then(|v| v.parse::<f64>().ok())
                            .map(|v| (v / 8.0 * 100.0).round() / 100.0)
                            .unwrap_or(0.0);
                        deck.guides.push(PptSlideGuide {
                            orient,
                            pos_pt,
                            color: String::new(),
                        });
                    } else if tag == "a:srgbClr" && in_guide_clr {
                        if let (Some(ref mut g), Some(val)) =
                            (cur_guide.as_mut(), parse_attr(e, "val"))
                        {
                            let clean = val.trim().trim_start_matches('#');
                            if clean.len() == 6 {
                                g.color = format!("#{}", clean.to_ascii_uppercase());
                            }
                        }
                    }
                }
                Ok(Event::End(ref e)) => {
                    let qn = e.name();
                    if qn.as_ref() == "p14:section" {
                        cur_section_name.clear();
                    } else if qn.as_ref() == "p:custShow" {
                        if let Some(cs) = cur_cust_show.take() {
                            raw_cust_shows.push(cs);
                        }
                    } else if qn.as_ref() == "p15:clr" {
                        in_guide_clr = false;
                    } else if qn.as_ref() == "p15:guide" {
                        in_guide_clr = false;
                        if let Some(g) = cur_guide.take() {
                            deck.guides.push(g);
                        }
                    }
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
        for (cname, rids) in raw_cust_shows {
            let indices: Vec<usize> = rids
                .iter()
                .filter_map(|rid| sld_rid_to_idx.get(rid).copied())
                .collect();
            if !cname.trim().is_empty() && !indices.is_empty() {
                deck.custom_shows.push(PptCustomShow {
                    name: cname,
                    slide_indices: indices,
                });
            }
        }
    }

    // Collect media files
    let names: Vec<String> = (0..archive.len())
        .filter_map(|i| archive.by_index(i).ok().map(|f| f.name().to_string()))
        .collect();
    for name in &names {
        if name.starts_with("ppt/media/") && !name.ends_with('/') {
            if let Ok(mut f) = archive.by_name(name) {
                let mut data = Vec::new();
                if f.read_to_end(&mut data).is_ok() {
                    if let Some(fname) = Path::new(name).file_name().and_then(|s| s.to_str()) {
                        deck.media.insert(fname.to_string(), B64.encode(data));
                    }
                }
            }
        }
    }

    let classic_authors = read_zip_text(&mut archive, "ppt/commentAuthors.xml")
        .map(|x| parse_classic_comment_authors(&x))
        .unwrap_or_default();
    let modern_authors = read_zip_text(&mut archive, "ppt/authors.xml")
        .map(|x| parse_modern_comment_authors(&x))
        .unwrap_or_default();

    // Read slides in numeric order
    let mut slide_files: Vec<(u32, String)> = names
        .iter()
        .filter_map(|n| {
            let rest = n.strip_prefix("ppt/slides/slide")?.strip_suffix(".xml")?;
            let num: u32 = rest.parse().ok()?;
            Some((num, n.clone()))
        })
        .collect();
    slide_files.sort_by_key(|(n, _)| *n);

    // The order of the slides is in the presentation, not in the file names
    if let Some(prels) = read_zip_text(&mut archive, "ppt/_rels/presentation.xml.rels") {
        let order: HashMap<String, usize> = parse_rels(&prels)
            .iter()
            .filter_map(|(rid, target)| {
                let path = ppt_keep::resolve("ppt/presentation.xml", target);
                Some((path, *sld_rid_to_idx.get(rid)?))
            })
            .collect();
        slide_files.sort_by_key(|(_, name)| order.get(name).copied().unwrap_or(usize::MAX));
    }
    let own_design = read_zip_text(&mut archive, "ppt/slideMasters/slideMaster1.xml")
        .is_some_and(|x| x == DEFAULT_SLIDE_MASTER_XML);
    let mut layout_names = HashMap::new();
    if !own_design {
        (deck.template, layout_names) = ppt_keep::read_template(&mut archive);
        deck.looks = ppt_look::read(&layout_names, |path| {
            let xml = read_zip_text(&mut archive, path)?;
            let deck = load_parents(&mut archive, path)?;
            Some((deck, parse_slide_layout_type(&xml, path)))
        });
    }

    let positions: HashMap<String, usize> = slide_files
        .iter()
        .enumerate()
        .map(|(i, (_, name))| (name.clone(), i))
        .collect();
    let mut parents: HashMap<String, Option<Deck>> = HashMap::new();
    for (num, sname) in slide_files {
        let rel_path = format!("ppt/slides/_rels/slide{num}.xml.rels");
        let rels = read_zip_text(&mut archive, &rel_path)
            .map(|x| parse_rels(&x))
            .unwrap_or_default();
        if let Some(sxml) = read_zip_text(&mut archive, &sname) {
            let mut charts_by_rid: HashMap<String, PptChartData> = HashMap::new();
            let typed_rels = ppt_keep::read_node(&mut archive, &rel_path).unwrap_or_default();
            for rel in typed_rels.nodes() {
                let kind = rel.attr("Type").unwrap_or("");
                let (Some(id), Some(target)) = (rel.attr("Id"), rel.attr("Target")) else {
                    continue;
                };
                if kind.ends_with("/chart") {
                    let full = ppt_keep::resolve(&sname, target);
                    if let Some(chxml) = read_zip_text(&mut archive, &full) {
                        let chart = parse_chart_xml(&ppt_frame::chart_xml(&chxml));
                        charts_by_rid.insert(id.to_string(), chart);
                    }
                }
            }
            let layout_path = rels
                .values()
                .find(|t| t.contains("slideLayout"))
                .map(|t| ppt_keep::resolve(&sname, t))
                .unwrap_or_default();
            if !parents.contains_key(&layout_path) {
                let mut parent = load_parents(&mut archive, &layout_path);
                if let Some(parent) = &mut parent {
                    parent.keep_theme_fonts = !deck.template.is_empty();
                }
                parents.insert(layout_path.clone(), parent);
            }
            let (sxml, objects) = ppt_object::extract(&sxml).unwrap_or_else(|| (sxml, Vec::new()));
            let flat = parents[&layout_path]
                .as_ref()
                .and_then(|p| p.flatten(&sxml, &rels));
            let mut all_rels = rels.clone();
            if let Some(parent) = &parents[&layout_path] {
                all_rels.extend(parent.pictures.clone());
            }
            let mut slide =
                parse_slide_xml(flat.as_deref().unwrap_or(&sxml), &all_rels, &charts_by_rid)?;
            slide.elements = std::mem::take(&mut slide.elements)
                .into_iter()
                .filter_map(|el| {
                    let Some(node) = el.object_index.and_then(|i| objects.get(i)) else {
                        return Some(el);
                    };
                    let node = node.clone();
                    let object = ppt_object::read(&mut archive, &sname, node, &positions)?;
                    Some(with_object(el, object, parents[&layout_path].as_ref()))
                })
                .collect();
            let elements = &mut slide.elements;
            ppt_frame::keep(&mut archive, &sname, &sxml, &positions, elements);
            for target in rels.values() {
                if target.contains("slideLayout") {
                    let norm = target.trim_start_matches("../");
                    let full = if norm.starts_with("ppt/") {
                        norm.to_string()
                    } else {
                        format!("ppt/{norm}")
                    };
                    if let Some(lxml) = read_zip_text(&mut archive, &full) {
                        slide.layout_type = parse_slide_layout_type(&lxml, &full);
                    } else {
                        slide.layout_type = layout_type_from_filename(&full).to_string();
                    }
                } else if target.contains("notesSlide") {
                    let norm = target.trim_start_matches("../");
                    let full = if norm.starts_with("ppt/") {
                        norm.to_string()
                    } else {
                        format!("ppt/{norm}")
                    };
                    if let Some(nxml) = read_zip_text(&mut archive, &full) {
                        slide.notes = parse_notes_text(&nxml);
                    }
                } else if target.contains("comments/") || target.contains("modernComment") {
                    let norm = target.trim_start_matches("../");
                    let full = if norm.starts_with("ppt/") {
                        norm.to_string()
                    } else {
                        format!("ppt/{norm}")
                    };
                    if let Some(cxml) = read_zip_text(&mut archive, &full) {
                        let mut parsed =
                            if full.contains("modernComment") || cxml.contains("p188:cm") {
                                parse_modern_slide_comments(&cxml, &modern_authors)
                            } else {
                                parse_classic_slide_comments(&cxml, &classic_authors)
                            };
                        slide.comments.append(&mut parsed);
                    }
                } else if target.contains("tags/") {
                    let norm = target.trim_start_matches("../");
                    let full = if norm.starts_with("ppt/") {
                        norm.to_string()
                    } else {
                        format!("ppt/{norm}")
                    };
                    if let Some(txml) = read_zip_text(&mut archive, &full) {
                        slide.tags.extend(parse_tags_xml(&txml));
                    }
                }
            }
            slide.source_layout = layout_names.get(&layout_path).cloned().unwrap_or_default();
            slide.source_layout_type = slide.layout_type.clone();
            if !sxml.contains("<p:bg>") && !slide.source_layout.is_empty() {
                slide.source_bg_key = slide.bg_key();
            }
            if let Some(parent) = parents[&layout_path].as_ref().filter(|_| !own_design) {
                let own = parent.recolored(&sxml);
                let parent = own.as_ref().unwrap_or(parent);
                let fill = parent.backdrop(Some(&sxml));
                slide.backdrop = fill.and_then(|f| ppt_look::backdrop(&f, &all_rels));
                slide.backdrop_for = Some(slide.flat_fill());
                if own.is_some() && !slide.source_layout.is_empty() {
                    let name = format!("{}#{sname}", slide.source_layout);
                    let master = layout_names.get(&parent.master_path);
                    let master = master.cloned().unwrap_or_default();
                    ppt_look::add(&mut deck.looks, parent, &name, &master, String::new());
                    slide.source_look = name;
                }
            }
            for el in &mut slide.elements {
                if slide.source_layout.is_empty() {
                    el.source_shape.clear();
                } else if !el.source_shape.is_empty() {
                    el.source_shape_key = el.shape_key(&slide.source_layout);
                }
            }
            slide.source_color_map = ppt_keep::read_color_map(&sxml);
            slide.source_timing = ppt_keep::read_timing(&sxml);
            if !slide.source_timing.is_empty() {
                slide.source_timing_key = slide.timing_key();
            }
            deck.slides.push(slide);
        }
    }
    for (idx, slide) in deck.slides.iter_mut().enumerate() {
        if let Some(sid) = sld_id_order.get(idx) {
            if let Some(sec_name) = sld_section_by_id.get(sid) {
                slide.section_title = sec_name.clone();
            }
        }
    }
    if let Some(hm_xml) = read_zip_text(&mut archive, "ppt/handoutMasters/handoutMaster1.xml") {
        let (hh, hf, hd) = parse_handout_master_xml(&hm_xml);
        deck.handout_header = hh;
        deck.handout_footer = hf;
        deck.handout_date = hd;
    }
    if let Some(nm_xml) = read_zip_text(&mut archive, "ppt/notesMasters/notesMaster1.xml") {
        let (nh, nf, nd) = parse_handout_master_xml(&nm_xml);
        deck.notes_header = nh;
        deck.notes_footer = nf;
        deck.notes_date = nd;
    }
    if deck.slides.is_empty() {
        deck.slides.push(PptSlide::default());
    }
    Ok(deck)
}

/// The element for an object, from the picture that stood for it.
fn with_object(pic: PptElement, mut object: PptObject, parent: Option<&Deck>) -> PptElement {
    let el = PptElement {
        id: pic.id.replacen("img", "obj", 1),
        kind: "object".into(),
        name: pic.name,
        alt_text: pic.alt_text,
        hidden: pic.hidden,
        x_pt: pic.x_pt,
        y_pt: pic.y_pt,
        w_pt: pic.w_pt,
        h_pt: pic.h_pt,
        rotation_deg: pic.rotation_deg,
        flip_h: pic.flip_h,
        flip_v: pic.flip_v,
        groups: pic.groups,
        source_id: pic.source_id,
        animation: pic.animation,
        animation_repeat_count: pic.animation_repeat_count,
        animation_auto_reverse: pic.animation_auto_reverse,
        animation_motion_path: pic.animation_motion_path,
        animation_color: pic.animation_color,
        animation_scale_pct: pic.animation_scale_pct,
        animation_spin_deg: pic.animation_spin_deg,
        fill_color: String::new(),
        stroke_color: String::new(),
        ..Default::default()
    };
    let (shown, inside) = ppt_object::preview_slide(&object)
        .and_then(|(xml, rels, inside)| {
            let flat = parent.and_then(|p| p.flatten(&xml, &rels));
            let slide = parse_slide_xml(flat.as_ref().unwrap_or(&xml), &rels, &HashMap::new());
            Some((slide.ok()?.elements, inside))
        })
        .unwrap_or_default();
    object.set_preview(&el, shown, inside);
    PptElement {
        object: Some(Box::new(object)),
        ..el
    }
}

/// The content from the file for each element of each slide, if it has one that still counts.
fn all_objects(deck: &PptDeckModel) -> Vec<Vec<Option<Cow<'_, PptObject>>>> {
    fn content(el: &PptElement) -> Option<Cow<'_, PptObject>> {
        match el.object.as_deref() {
            Some(own) => Some(Cow::Borrowed(own)),
            None => ppt_frame::current(el).map(Cow::Owned),
        }
    }
    let slides = deck.slides.iter();
    slides
        .map(|s| s.elements.iter().map(content).collect())
        .collect()
}

/// The design of this app: one master with the standard layouts.
fn default_design(deck: &PptDeckModel) -> Vec<PptTemplatePart> {
    let accent_clean = deck.theme_accent.trim().trim_start_matches('#');
    let theme_xml =
        if accent_clean.len() == 6 && accent_clean.chars().all(|c| c.is_ascii_hexdigit()) {
            DEFAULT_PPT_THEME_XML.replace(
                r#"<a:accent1><a:srgbClr val="C43E1C"/></a:accent1>"#,
                &format!(
                    r#"<a:accent1><a:srgbClr val="{}"/></a:accent1>"#,
                    accent_clean.to_ascii_uppercase()
                ),
            )
        } else {
            DEFAULT_PPT_THEME_XML.to_string()
        };
    let mut master_rels = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
    );
    for li in 1..=PPT16_LAYOUT_DEFS.len() {
        master_rels.push_str(&format!(
            r#"
  <Relationship Id="rId{li}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout{li}.xml"/>"#
        ));
    }
    master_rels.push_str(
        r#"
  <Relationship Id="rId12" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>"#,
    );
    let part = |path: &str, kind: &str, xml: String, rels: String| PptTemplatePart {
        path: path.into(),
        content_type: format!("application/vnd.openxmlformats-officedocument.{kind}+xml"),
        xml,
        rels,
        ..Default::default()
    };
    let mut master = part(
        "ppt/slideMasters/slideMaster1.xml",
        "presentationml.slideMaster",
        DEFAULT_SLIDE_MASTER_XML.into(),
        master_rels,
    );
    master.master_id = 2147483648;
    let theme = part("ppt/theme/theme1.xml", "theme", theme_xml, String::new());
    let mut parts = vec![theme, master];
    for (i, &(_key, ooxml_type, disp_name)) in PPT16_LAYOUT_DEFS.iter().enumerate() {
        parts.push(part(
            &format!("ppt/slideLayouts/slideLayout{}.xml", i + 1),
            "presentationml.slideLayout",
            build_slide_layout_xml(ooxml_type, disp_name),
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>"#
                .into(),
        ));
    }
    parts
}

/// The design from the file, with the accent colour that the user may have chosen since.
fn kept_design(deck: &PptDeckModel) -> Vec<PptTemplatePart> {
    let mut parts = deck.template.clone();
    let accent = deck.theme_accent.trim().trim_start_matches('#');
    let is_theme = |p: &&PptTemplatePart| p.path == "ppt/theme/theme1.xml";
    let before = parts
        .iter()
        .find(is_theme)
        .map(|p| parse_theme_accent1(&p.xml))
        .unwrap_or_default();
    let valid = accent.len() == 6 && accent.chars().all(|c| c.is_ascii_hexdigit());
    if valid && !before.trim_start_matches('#').eq_ignore_ascii_case(accent) {
        for part in parts
            .iter_mut()
            .filter(|p| p.path.starts_with("ppt/theme/"))
        {
            if let Some(xml) = ppt_keep::set_accent1(&part.xml, &accent.to_ascii_uppercase()) {
                part.xml = xml;
            }
        }
    }
    parts
}

/// The layout in `design` for a slide.
fn layout_for<'a>(slide: &PptSlide, design: &'a [PptTemplatePart]) -> &'a str {
    let layouts = || {
        design
            .iter()
            .filter(|p| p.path.starts_with("ppt/slideLayouts/"))
    };
    let kept = layouts().find(|p| p.path == slide.source_layout);
    if slide.layout_type == slide.source_layout_type {
        if let Some(part) = kept {
            return &part.path;
        }
    }
    let wanted = layout_num_for_type(&slide.layout_type);
    let same = |p: &&PptTemplatePart| {
        layout_num_for_type(&parse_slide_layout_type(&p.xml, &p.path)) == wanted
    };
    let found = layouts().find(same).or(kept).or_else(|| layouts().next());
    found.map_or("", |p| &p.path)
}

pub fn write_pptx_bytes(deck: &PptDeckModel, is_template: bool) -> Result<Vec<u8>, String> {
    let mut buf = Vec::new();
    {
        let mut zip = ZipWriter::new(Cursor::new(&mut buf));
        let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);

        let pres_ct = if is_template {
            "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
        } else {
            "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
        };

        let mut ct = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Override PartName="/ppt/presentation.xml" ContentType="{pres_ct}"/>
  <Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>
  <Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>
  <Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>"#
        );
        let design = if deck.template.is_empty() {
            default_design(deck)
        } else {
            kept_design(deck)
        };
        for part in &design {
            ct.push_str(&format!(
                r#"<Override PartName="/{}" ContentType="{}"/>"#,
                xml_escape(&part.path),
                xml_escape(&part.content_type)
            ));
        }
        let objects = all_objects(deck);
        let elements = || {
            let slides = deck.slides.iter().zip(&objects);
            slides.flat_map(|(slide, kept)| slide.elements.iter().zip(kept))
        };
        let kept = elements().filter_map(|(el, object)| Some((el, object.as_ref()?)));
        for (k, (el, object)) in kept.enumerate() {
            for (path, part) in object.parts(k + 1, el) {
                ct.push_str(&format!(
                    r#"<Override PartName="/{path}" ContentType="{}"/>"#,
                    xml_escape(&part.content_type)
                ));
            }
        }
        let has_any_comments = deck.slides.iter().any(|s| !s.comments.is_empty());
        let has_any_notes = deck.slides.iter().any(|s| !s.notes.trim().is_empty())
            || !deck.notes_header.trim().is_empty()
            || !deck.notes_footer.trim().is_empty()
            || !deck.notes_date.trim().is_empty();
        let has_handout_master = !deck.handout_header.trim().is_empty()
            || !deck.handout_footer.trim().is_empty()
            || !deck.handout_date.trim().is_empty();
        let hm_theme_num: usize = if has_any_notes { 3 } else { 2 };
        if has_any_comments {
            ct.push_str(
                r#"<Override PartName="/ppt/commentAuthors.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml"/>"#,
            );
        }
        if has_any_notes {
            ct.push_str(
                r#"<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/><Override PartName="/ppt/theme/theme2.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>"#,
            );
        }
        if has_handout_master {
            ct.push_str(&format!(
                r#"<Override PartName="/ppt/handoutMasters/handoutMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.handoutMaster+xml"/><Override PartName="/ppt/theme/theme{hm_theme_num}.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>"#
            ));
        }
        for i in 1..=deck.slides.len() {
            ct.push_str(&format!(
                r#"<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>"#
            ));
            if !deck.slides[i - 1].notes.trim().is_empty() {
                ct.push_str(&format!(
                    r#"<Override PartName="/ppt/notesSlides/notesSlide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>"#
                ));
            }
            if !deck.slides[i - 1].comments.is_empty() {
                ct.push_str(&format!(
                    r#"<Override PartName="/ppt/comments/comment{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.comments+xml"/>"#
                ));
            }
        }
        let total_charts = elements()
            .filter(|(el, kept)| el.kind == "chart" && el.chart.is_some() && kept.is_none())
            .count();
        if total_charts > 0 {
            ct.push_str(
                r#"<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>"#,
            );
        }
        let has_wav_media = deck
            .media
            .keys()
            .any(|k| k.to_ascii_lowercase().ends_with(".wav"))
            || deck.slides.iter().any(|s| {
                !s.transition_sound_name.trim().is_empty()
                    || s.elements.iter().any(|el| {
                        el.kind == "audio" && el.audio_name.to_ascii_lowercase().ends_with(".wav")
                    })
            });
        if has_wav_media {
            ct.push_str(r#"<Default Extension="wav" ContentType="audio/x-wav"/>"#);
        }
        let has_mp3_media = deck
            .media
            .keys()
            .any(|k| k.to_ascii_lowercase().ends_with(".mp3"))
            || deck.slides.iter().any(|s| {
                s.elements.iter().any(|el| {
                    el.kind == "audio" && el.audio_name.to_ascii_lowercase().ends_with(".mp3")
                })
            });
        if has_mp3_media {
            ct.push_str(r#"<Default Extension="mp3" ContentType="audio/mpeg"/>"#);
        }
        let has_m4a_media = deck
            .media
            .keys()
            .any(|k| k.to_ascii_lowercase().ends_with(".m4a"))
            || deck.slides.iter().any(|s| {
                s.elements.iter().any(|el| {
                    el.kind == "audio" && el.audio_name.to_ascii_lowercase().ends_with(".m4a")
                })
            });
        if has_m4a_media {
            ct.push_str(r#"<Default Extension="m4a" ContentType="audio/mp4"/>"#);
        }
        ct.push_str(&media_types(
            deck.media.keys(),
            &[
                "rels", "xml", "png", "jpg", "jpeg", "xlsx", "wav", "mp3", "m4a",
            ],
        ));
        for ci in 1..=total_charts {
            ct.push_str(&format!(
                r#"<Override PartName="/ppt/charts/chart{ci}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/><Override PartName="/ppt/charts/style{ci}.xml" ContentType="application/vnd.ms-office.chartstyle+xml"/><Override PartName="/ppt/charts/colors{ci}.xml" ContentType="application/vnd.ms-office.chartcolorstyle+xml"/>"#
            ));
        }
        let has_custom_props = !deck.custom_props.is_empty();
        if has_custom_props {
            ct.push_str(
                r#"<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>"#,
            );
        }
        let has_pres_tags = deck.tags.iter().any(|(k, _)| !k.trim().is_empty());
        let slide_tag_count = deck
            .slides
            .iter()
            .filter(|s| s.tags.iter().any(|(k, _)| !k.trim().is_empty()))
            .count();
        let total_tag_parts = usize::from(has_pres_tags) + slide_tag_count;
        for ti in 1..=total_tag_parts {
            ct.push_str(&format!(
                r#"<Override PartName="/ppt/tags/tag{ti}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tags+xml"/>"#
            ));
        }
        ct.push_str("</Types>");
        zip.start_file("[Content_Types].xml", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(ct.as_bytes()).map_err(|e| e.to_string())?;

        let thumb_bytes = if !deck.thumbnail_b64.trim().is_empty() {
            B64.decode(deck.thumbnail_b64.trim())
                .ok()
                .filter(|v| !v.is_empty())
        } else {
            None
        };
        let mut root_rels = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>"#,
        );
        if thumb_bytes.is_some() {
            root_rels.push_str(
                "\n  <Relationship Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail\" Target=\"docProps/thumbnail.jpeg\"/>",
            );
        }
        if has_custom_props {
            root_rels.push_str(
                "\n  <Relationship Id=\"rId5\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties\" Target=\"docProps/custom.xml\"/>",
            );
        }
        root_rels.push_str("\n</Relationships>");
        zip.start_file("_rels/.rels", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(root_rels.as_bytes())
            .map_err(|e| e.to_string())?;
        if let Some(ref raw_thumb) = thumb_bytes {
            zip.start_file("docProps/thumbnail.jpeg", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(raw_thumb).map_err(|e| e.to_string())?;
        }
        if has_custom_props {
            let mut keys: Vec<&String> = deck.custom_props.keys().collect();
            keys.sort();
            let mut cpxml = String::from(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">"#,
            );
            for (idx, k) in keys.iter().enumerate() {
                let v = &deck.custom_props[*k];
                let pid = idx + 2;
                let vt_body = if let Ok(iv) = v.trim().parse::<i32>() {
                    format!("<vt:i4>{iv}</vt:i4>")
                } else {
                    format!("<vt:lpwstr>{}</vt:lpwstr>", xml_escape(v))
                };
                cpxml.push_str(&format!(
                    r#"<property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="{pid}" name="{}">{vt_body}</property>"#,
                    xml_escape(k)
                ));
            }
            cpxml.push_str("</Properties>");
            zip.start_file("docProps/custom.xml", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(cpxml.as_bytes()).map_err(|e| e.to_string())?;
        }

        let notes_count = deck
            .slides
            .iter()
            .filter(|s| !s.notes.trim().is_empty())
            .count();
        let creator = if deck.doc_author.trim().is_empty() {
            "HMS-ESHOW"
        } else {
            deck.doc_author.trim()
        };
        let mut core_xml = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">"#,
        );
        if !deck.doc_title.trim().is_empty() {
            core_xml.push_str(&format!(
                "\n  <dc:title>{}</dc:title>",
                xml_escape(deck.doc_title.trim())
            ));
        }
        if !deck.doc_subject.trim().is_empty() {
            core_xml.push_str(&format!(
                "\n  <dc:subject>{}</dc:subject>",
                xml_escape(deck.doc_subject.trim())
            ));
        }
        if !deck.doc_category.trim().is_empty() {
            core_xml.push_str(&format!(
                "\n  <cp:category>{}</cp:category>",
                xml_escape(deck.doc_category.trim())
            ));
        }
        if !deck.doc_keywords.trim().is_empty() {
            core_xml.push_str(&format!(
                "\n  <cp:keywords>{}</cp:keywords>",
                xml_escape(deck.doc_keywords.trim())
            ));
        }
        if !deck.doc_description.trim().is_empty() {
            core_xml.push_str(&format!(
                "\n  <dc:description>{}</dc:description>",
                xml_escape(deck.doc_description.trim())
            ));
        }
        if !deck.doc_status.trim().is_empty() {
            core_xml.push_str(&format!(
                "\n  <cp:contentStatus>{}</cp:contentStatus>",
                xml_escape(deck.doc_status.trim())
            ));
        }
        let last_mod_by = if deck.doc_last_modified_by.trim().is_empty() {
            creator
        } else {
            deck.doc_last_modified_by.trim()
        };
        let rev_val = if deck.doc_revision.trim().is_empty() {
            "1"
        } else {
            deck.doc_revision.trim()
        };
        core_xml.push_str(&format!(
            "\n  <dc:creator>{}</dc:creator>\n  <cp:lastModifiedBy>{}</cp:lastModifiedBy>\n  <cp:revision>{}</cp:revision>",
            xml_escape(creator),
            xml_escape(last_mod_by),
            xml_escape(rev_val)
        ));
        if !deck.doc_created_utc.trim().is_empty() {
            core_xml.push_str(&format!(
                "\n  <dcterms:created xsi:type=\"dcterms:W3CDTF\">{}</dcterms:created>",
                xml_escape(deck.doc_created_utc.trim())
            ));
        }
        if !deck.doc_modified_utc.trim().is_empty() {
            core_xml.push_str(&format!(
                "\n  <dcterms:modified xsi:type=\"dcterms:W3CDTF\">{}</dcterms:modified>",
                xml_escape(deck.doc_modified_utc.trim())
            ));
        }
        core_xml.push_str("\n</cp:coreProperties>");
        zip.start_file("docProps/core.xml", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(core_xml.as_bytes())
            .map_err(|e| e.to_string())?;

        let hidden_count = deck.slides.iter().filter(|s| s.hidden).count();
        let pres_fmt_line = if !deck.presentation_format.trim().is_empty() {
            format!(
                "\n  <PresentationFormat>{}</PresentationFormat>",
                xml_escape(deck.presentation_format.trim())
            )
        } else {
            String::new()
        };
        let mut app_extra = String::new();
        if !deck.doc_manager.trim().is_empty() {
            app_extra.push_str(&format!(
                "\n  <Manager>{}</Manager>",
                xml_escape(deck.doc_manager.trim())
            ));
        }
        if !deck.doc_company.trim().is_empty() {
            app_extra.push_str(&format!(
                "\n  <Company>{}</Company>",
                xml_escape(deck.doc_company.trim())
            ));
        }
        if !deck.doc_hyperlink_base.trim().is_empty() {
            app_extra.push_str(&format!(
                "\n  <HyperlinkBase>{}</HyperlinkBase>",
                xml_escape(deck.doc_hyperlink_base.trim())
            ));
        }
        let app_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>HMS-ESHOW (HMS-ESUITE)</Application>{pres_fmt_line}
  <Slides>{}</Slides>
  <Notes>{notes_count}</Notes>
  <HiddenSlides>{hidden_count}</HiddenSlides>{app_extra}
  <AppVersion>16.0000</AppVersion>
</Properties>"#,
            deck.slides.len()
        );
        zip.start_file("docProps/app.xml", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(app_xml.as_bytes())
            .map_err(|e| e.to_string())?;

        // Write media
        for (fname, b64) in &deck.media {
            if let Ok(raw) = B64.decode(b64) {
                let safe = Path::new(fname)
                    .file_name()
                    .and_then(|n| n.to_str())
                    .unwrap_or("image.png");
                zip.start_file(format!("ppt/media/{safe}"), opts)
                    .map_err(|e| e.to_string())?;
                zip.write_all(&raw).map_err(|e| e.to_string())?;
            }
        }

        // Minimal theme, slideMaster1, slideLayout1 & props required by PowerPoint
        zip.start_file("ppt/presProps.xml", opts)
            .map_err(|e| e.to_string())?;
        let st_norm = deck.slideshow_type.trim().to_ascii_lowercase();
        let has_range = deck.slideshow_range_start >= 1
            && deck.slideshow_range_end >= deck.slideshow_range_start;
        let pen_clean = deck.slideshow_pen_color.trim().trim_start_matches('#');
        let has_pen = pen_clean.len() == 6 && pen_clean.chars().all(|c| c.is_ascii_hexdigit());
        let has_custom_show_pr = deck.slideshow_loop
            || deck.show_without_animation
            || matches!(st_norm.as_str(), "kiosk" | "browse")
            || deck.slideshow_manual_advance
            || deck.slideshow_no_narration
            || has_range
            || has_pen;
        let pres_props_xml = if has_custom_show_pr {
            let loop_attr = if deck.slideshow_loop || st_norm == "kiosk" {
                r#" loop="1""#
            } else {
                ""
            };
            let narr_attr = if deck.slideshow_no_narration {
                r#" showNarration="0""#
            } else {
                r#" showNarration="1""#
            };
            let anim_attr = if deck.show_without_animation {
                r#" showAnimation="0""#
            } else {
                ""
            };
            let timing_attr = if deck.slideshow_manual_advance {
                r#" useTimings="0""#
            } else {
                ""
            };
            let mode_xml = match st_norm.as_str() {
                "kiosk" => {
                    let restart = if deck.slideshow_kiosk_restart_ms > 0 {
                        deck.slideshow_kiosk_restart_ms
                    } else {
                        300_000
                    };
                    format!(r#"<p:kiosk restart="{restart}"/>"#)
                }
                "browse" => r#"<p:browse showScrollbar="1"/>"#.to_string(),
                _ => "<p:present/>".to_string(),
            };
            let range_xml = if has_range {
                format!(
                    r#"<p:sldRg st="{}" end="{}"/>"#,
                    deck.slideshow_range_start, deck.slideshow_range_end
                )
            } else {
                "<p:sldAll/>".to_string()
            };
            let pen_xml = if has_pen {
                format!(
                    r#"<p:penClr><a:srgbClr val="{}"/></p:penClr>"#,
                    pen_clean.to_ascii_uppercase()
                )
            } else {
                String::new()
            };
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:showPr{loop_attr}{narr_attr}{anim_attr}{timing_attr}>{mode_xml}{range_xml}{pen_xml}</p:showPr></p:presentationPr>"#
            )
        } else {
            DEFAULT_PRES_PROPS_XML.to_string()
        };
        zip.write_all(pres_props_xml.as_bytes())
            .map_err(|e| e.to_string())?;
        zip.start_file("ppt/viewProps.xml", opts)
            .map_err(|e| e.to_string())?;
        let vp_lv = deck.view_last_view.trim();
        let vp_zoom = if deck.view_zoom_pct > 0 {
            deck.view_zoom_pct.clamp(10, 400)
        } else {
            0
        };
        let vp_grid_emu = if deck.grid_spacing_pt > 0.1 {
            (deck.grid_spacing_pt.clamp(1.0, 144.0) * EMU_PER_PT).round() as i64
        } else {
            76200
        };
        let sc_attr = match deck.view_show_comments {
            Some(false) => r#" showComments="0""#,
            Some(true) => r#" showComments="1""#,
            None => "",
        };
        let view_props_xml = if !vp_lv.is_empty()
            || vp_zoom > 0
            || vp_grid_emu != 76200
            || !sc_attr.is_empty()
        {
            let lv_attr = if !vp_lv.is_empty() {
                format!(r#" lastView="{}""#, xml_escape(vp_lv))
            } else {
                String::new()
            };
            let sld_view_xml = if vp_zoom > 0 {
                format!(
                    r#"<p:slideViewPr><p:cSldViewPr><p:cViewPr varScale="0"><p:scale><a:sx n="{vp_zoom}" d="100"/><a:sy n="{vp_zoom}" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr><p:guideLst/></p:cSldViewPr></p:slideViewPr>"#
                )
            } else {
                String::new()
            };
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"{lv_attr}{sc_attr}>{sld_view_xml}<p:gridSpacing cx="{vp_grid_emu}" cy="{vp_grid_emu}"/></p:viewPr>"#
            )
        } else {
            DEFAULT_VIEW_PROPS_XML.to_string()
        };
        zip.write_all(view_props_xml.as_bytes())
            .map_err(|e| e.to_string())?;
        zip.start_file("ppt/tableStyles.xml", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(DEFAULT_TABLE_STYLES_XML.as_bytes())
            .map_err(|e| e.to_string())?;

        for part in &design {
            zip.start_file(part.path.as_str(), opts)
                .map_err(|e| e.to_string())?;
            let data = if part.data_b64.is_empty() {
                part.xml.clone().into_bytes()
            } else {
                B64.decode(&part.data_b64).map_err(|e| e.to_string())?
            };
            zip.write_all(&data).map_err(|e| e.to_string())?;
            if let (false, Some((dir, file))) = (part.rels.is_empty(), part.path.rsplit_once('/')) {
                zip.start_file(format!("{dir}/_rels/{file}.rels"), opts)
                    .map_err(|e| e.to_string())?;
                zip.write_all(part.rels.as_bytes())
                    .map_err(|e| e.to_string())?;
            }
        }
        // The notes and the handouts have a copy of the first theme
        let theme_xml = design
            .iter()
            .find(|p| p.path == "ppt/theme/theme1.xml" && p.rels.is_empty())
            .map_or(DEFAULT_PPT_THEME_XML, |p| &p.xml);
        // rId1 is the first master
        let mut master_ids = String::new();
        let mut more_masters = String::new();
        for (i, part) in design
            .iter()
            .filter(|p| p.path.starts_with("ppt/slideMasters/"))
            .enumerate()
        {
            let rid = match i {
                0 => "rId1".to_string(),
                _ => format!("rIdMaster{}", i + 1),
            };
            let id = match part.master_id {
                0 => String::new(),
                id => format!(r#" id="{id}""#),
            };
            master_ids.push_str(&format!(r#"<p:sldMasterId{id} r:id="{rid}"/>"#));
            if i > 0 {
                more_masters.push_str(&format!(
                    r#"<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="{}"/>"#,
                    part.path.trim_start_matches("ppt/")
                ));
            }
        }

        // presentation.xml & rels
        let mut pres_rels = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>"#,
        );
        pres_rels.push_str(&more_masters);
        let mut sld_id_lst = String::new();
        for i in 1..=deck.slides.len() {
            let rid = format!("rId{}", i + 5);
            let sid = 255 + i;
            pres_rels.push_str(&format!(
                r#"<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>"#
            ));
            sld_id_lst.push_str(&format!(r#"<p:sldId id="{sid}" r:id="{rid}"/>"#));
        }
        let mut author_id_map: HashMap<String, (u32, String)> = HashMap::new();
        let mut author_order: Vec<(u32, String, String, u32)> = Vec::new();
        let mut next_pres_rid = deck.slides.len() + 6;
        if has_any_comments {
            let ca_rid = format!("rId{next_pres_rid}");
            next_pres_rid += 1;
            pres_rels.push_str(&format!(
                r#"<Relationship Id="{ca_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors" Target="commentAuthors.xml"/>"#
            ));
            for s in &deck.slides {
                for c in &s.comments {
                    let aname = if c.author.trim().is_empty() {
                        "HMS Reviewer".to_string()
                    } else {
                        c.author.trim().to_string()
                    };
                    if let Some((aid, _)) = author_id_map.get(&aname) {
                        if let Some(entry) = author_order.iter_mut().find(|e| e.0 == *aid) {
                            entry.3 += 1;
                        }
                    } else {
                        let aid = author_order.len() as u32;
                        let init = if !c.initials.trim().is_empty() {
                            c.initials.trim().to_string()
                        } else {
                            aname
                                .split_whitespace()
                                .filter_map(|w| w.chars().next())
                                .take(2)
                                .collect::<String>()
                                .to_uppercase()
                        };
                        author_id_map.insert(aname.clone(), (aid, init.clone()));
                        author_order.push((aid, aname, init, 1));
                    }
                }
            }
            let mut ca_xml = String::from(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:cmAuthorLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">"#,
            );
            for (aid, name, init, last_idx) in &author_order {
                ca_xml.push_str(&format!(
                    r#"<p:cmAuthor id="{aid}" name="{}" initials="{}" lastIdx="{last_idx}" clrIdx="{aid}"/>"#,
                    xml_escape(name),
                    xml_escape(init)
                ));
            }
            ca_xml.push_str("</p:cmAuthorLst>");
            zip.start_file("ppt/commentAuthors.xml", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(ca_xml.as_bytes())
                .map_err(|e| e.to_string())?;
        }
        let notes_master_id_xml = if has_any_notes {
            let nm_rid = format!("rId{next_pres_rid}");
            next_pres_rid += 1;
            pres_rels.push_str(&format!(
                r#"<Relationship Id="{nm_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="notesMasters/notesMaster1.xml"/>"#
            ));
            zip.start_file("ppt/theme/theme2.xml", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(theme_xml.as_bytes())
                .map_err(|e| e.to_string())?;
            zip.start_file("ppt/notesMasters/notesMaster1.xml", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(
                build_notes_master_xml(&deck.notes_header, &deck.notes_footer, &deck.notes_date)
                    .as_bytes(),
            )
            .map_err(|e| e.to_string())?;
            zip.start_file("ppt/notesMasters/_rels/notesMaster1.xml.rels", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(
                br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme2.xml"/></Relationships>"#,
            )
            .map_err(|e| e.to_string())?;
            format!(
                r#"<p:notesMasterIdLst><p:notesMasterId r:id="{nm_rid}"/></p:notesMasterIdLst>"#
            )
        } else {
            String::new()
        };
        let handout_master_id_xml = if has_handout_master {
            let hm_rid = format!("rId{next_pres_rid}");
            next_pres_rid += 1;
            pres_rels.push_str(&format!(
                r#"<Relationship Id="{hm_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/handoutMaster" Target="handoutMasters/handoutMaster1.xml"/>"#
            ));
            zip.start_file(format!("ppt/theme/theme{hm_theme_num}.xml"), opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(theme_xml.as_bytes())
                .map_err(|e| e.to_string())?;
            zip.start_file("ppt/handoutMasters/handoutMaster1.xml", opts)
                .map_err(|e| e.to_string())?;
            let hm_xml = build_handout_master_xml(
                &deck.handout_header,
                &deck.handout_footer,
                &deck.handout_date,
            );
            zip.write_all(hm_xml.as_bytes())
                .map_err(|e| e.to_string())?;
            zip.start_file("ppt/handoutMasters/_rels/handoutMaster1.xml.rels", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(
                format!(
                    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme{hm_theme_num}.xml"/></Relationships>"#
                )
                .as_bytes(),
            )
            .map_err(|e| e.to_string())?;
            format!(
                r#"<p:handoutMasterIdLst><p:handoutMasterId r:id="{hm_rid}"/></p:handoutMasterIdLst>"#
            )
        } else {
            String::new()
        };
        let mut tag_part_seq: usize = 0;
        let pres_cust_data_xml = if has_pres_tags {
            tag_part_seq += 1;
            let tag_rid = format!("rId{next_pres_rid}");
            pres_rels.push_str(&format!(
                r#"<Relationship Id="{tag_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tags" Target="tags/tag{tag_part_seq}.xml"/>"#
            ));
            let txml = build_tags_xml(&deck.tags);
            zip.start_file(format!("ppt/tags/tag{tag_part_seq}.xml"), opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(txml.as_bytes()).map_err(|e| e.to_string())?;
            format!(r#"<p:custDataLst><p:tags r:id="{tag_rid}"/></p:custDataLst>"#)
        } else {
            String::new()
        };
        pres_rels.push_str("</Relationships>");
        zip.start_file("ppt/_rels/presentation.xml.rels", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(pres_rels.as_bytes())
            .map_err(|e| e.to_string())?;

        let sw_emu = (deck.slide_width_pt * EMU_PER_PT).round() as u64;
        let sh_emu = (deck.slide_height_pt * EMU_PER_PT).round() as u64;
        let has_sections = deck
            .slides
            .iter()
            .any(|s| !s.section_title.trim().is_empty());
        let mut pres_ext_inner = String::new();
        if has_sections {
            let mut groups: Vec<(String, Vec<usize>)> = Vec::new();
            let mut active_name = String::from("Mặc định");
            for (idx, s) in deck.slides.iter().enumerate() {
                let sname = s.section_title.trim();
                let target_name = if !sname.is_empty() {
                    active_name = sname.to_string();
                    sname.to_string()
                } else {
                    active_name.clone()
                };
                if let Some(last) = groups.last_mut() {
                    if last.0 == target_name {
                        last.1.push(256 + idx);
                        continue;
                    }
                }
                groups.push((target_name, vec![256 + idx]));
            }
            pres_ext_inner.push_str(
                r#"<p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">"#,
            );
            for (gi, (name, sids)) in groups.iter().enumerate() {
                pres_ext_inner.push_str(&format!(
                    r#"<p14:section name="{}" id="{{A5000000-0000-4000-8000-00000000{:04X}}}"><p14:sldIdLst>"#,
                    xml_escape(name),
                    gi + 1
                ));
                for sid in sids {
                    pres_ext_inner.push_str(&format!(r#"<p14:sldId id="{sid}"/>"#));
                }
                pres_ext_inner.push_str("</p14:sldIdLst></p14:section>");
            }
            pres_ext_inner.push_str("</p14:sectionLst></p:ext>");
        }
        if !deck.guides.is_empty() {
            pres_ext_inner.push_str(
                r#"<p:ext uri="{EFAFB233-063F-42B5-8137-9DF3F51BA10A}"><p15:sldGuideLst xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main">"#,
            );
            for (gi, g) in deck.guides.iter().enumerate() {
                let gid = gi + 1;
                let orient_attr = if g.orient.trim().eq_ignore_ascii_case("horz")
                    || g.orient.trim().eq_ignore_ascii_case("horizontal")
                {
                    r#" orient="horz""#
                } else {
                    ""
                };
                let pos_units = (g.pos_pt * 8.0).round() as i64;
                let col_clean = g.color.trim().trim_start_matches('#');
                let clr_hex =
                    if col_clean.len() == 6 && col_clean.chars().all(|c| c.is_ascii_hexdigit()) {
                        col_clean.to_ascii_uppercase()
                    } else {
                        "699605".to_string()
                    };
                pres_ext_inner.push_str(&format!(
                    r#"<p15:guide id="{gid}"{orient_attr} pos="{pos_units}" userDrawn="1"><p15:clr><a:srgbClr val="{clr_hex}"/></p15:clr></p15:guide>"#
                ));
            }
            pres_ext_inner.push_str("</p15:sldGuideLst></p:ext>");
        }
        let sec_ext_xml = if pres_ext_inner.is_empty() {
            String::new()
        } else {
            format!("<p:extLst>{pres_ext_inner}</p:extLst>")
        };
        let mut pres_attrs = String::new();
        if deck.first_slide_num >= 2 {
            pres_attrs.push_str(&format!(r#" firstSlideNum="{}""#, deck.first_slide_num));
        }
        if deck.embed_truetype_fonts {
            pres_attrs.push_str(r#" embedTrueTypeFonts="1""#);
        }
        if deck.save_subset_fonts {
            pres_attrs.push_str(r#" saveSubsetFonts="1""#);
        }
        if let Some(acp) = deck.auto_compress_pictures {
            pres_attrs.push_str(if acp {
                r#" autoCompressPictures="1""#
            } else {
                r#" autoCompressPictures="0""#
            });
        }
        if deck.rtl {
            pres_attrs.push_str(r#" rtl="1""#);
        }
        if deck.hide_special_placeholders_on_title {
            pres_attrs.push_str(r#" showSpecialPlsOnTitleSld="0""#);
        }
        if deck.remove_personal_info_on_save {
            pres_attrs.push_str(r#" removePersonalInfoOnSave="1""#);
        }
        let cust_show_xml = if !deck.custom_shows.is_empty() {
            let mut inner = String::new();
            for (ci, cs) in deck.custom_shows.iter().enumerate() {
                let cname = cs.name.trim();
                if cname.is_empty() {
                    continue;
                }
                let mut slds = String::new();
                for &si in &cs.slide_indices {
                    if si < deck.slides.len() {
                        let rid = format!("rId{}", si + 6);
                        slds.push_str(&format!(r#"<p:sld r:id="{rid}"/>"#));
                    }
                }
                if !slds.is_empty() {
                    inner.push_str(&format!(
                        r#"<p:custShow name="{}" id="{ci}"><p:sldLst>{slds}</p:sldLst></p:custShow>"#,
                        xml_escape(cname)
                    ));
                }
            }
            if inner.is_empty() {
                String::new()
            } else {
                format!("<p:custShowLst>{inner}</p:custShowLst>")
            }
        } else {
            String::new()
        };
        let photo_album_xml = if deck.photo_album_bw
            || deck.photo_album_show_captions
            || !deck.photo_album_layout.trim().is_empty()
            || !deck.photo_album_frame.trim().is_empty()
        {
            let mut attrs = String::new();
            if deck.photo_album_bw {
                attrs.push_str(r#" bw="1""#);
            }
            if deck.photo_album_show_captions {
                attrs.push_str(r#" showCaptions="1""#);
            }
            if !deck.photo_album_layout.trim().is_empty() {
                attrs.push_str(&format!(
                    r#" layout="{}""#,
                    xml_escape(deck.photo_album_layout.trim())
                ));
            }
            if !deck.photo_album_frame.trim().is_empty() {
                attrs.push_str(&format!(
                    r#" frame="{}""#,
                    xml_escape(deck.photo_album_frame.trim())
                ));
            }
            format!("<p:photoAlbum{attrs}/>")
        } else {
            String::new()
        };
        let modify_verifier_xml = if !deck.modify_verifier_hash_b64.trim().is_empty()
            && !deck.modify_verifier_salt_b64.trim().is_empty()
        {
            let alg = if deck.modify_verifier_algorithm.trim().is_empty() {
                "SHA-512"
            } else {
                deck.modify_verifier_algorithm.trim()
            };
            let spin = if deck.modify_verifier_spin_count > 0 {
                deck.modify_verifier_spin_count
            } else {
                100000
            };
            format!(
                r#"<p:modifyVerifier cryptProviderType="rsaAES" cryptAlgorithmClass="hash" cryptAlgorithmType="typeAny" cryptAlgorithmSid="14" spinValue="{spin}" saltData="{}" hashData="{}" cryptProvider="Microsoft Enhanced RSA and AES Cryptographic Provider" algIdExt="0" cryptProviderTypeExt="0" algorithmName="{}"/>"#,
                xml_escape(deck.modify_verifier_salt_b64.trim()),
                xml_escape(deck.modify_verifier_hash_b64.trim()),
                xml_escape(alg)
            )
        } else {
            String::new()
        };
        let pres_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"{pres_attrs}>
  <p:sldMasterIdLst>{master_ids}</p:sldMasterIdLst>
  {notes_master_id_xml}
  {handout_master_id_xml}
  <p:sldIdLst>{sld_id_lst}</p:sldIdLst>
  <p:sldSz cx="{sw_emu}" cy="{sh_emu}"/>
  <p:notesSz cx="{sh_emu}" cy="{sw_emu}"/>{cust_show_xml}{photo_album_xml}{pres_cust_data_xml}{modify_verifier_xml}{sec_ext_xml}
</p:presentation>"#
        );
        zip.start_file("ppt/presentation.xml", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(pres_xml.as_bytes())
            .map_err(|e| e.to_string())?;

        // Individual slides & notes
        let mut chart_seq: usize = 0;
        let mut object_seq: usize = 0;
        let mut auto_written_posters: std::collections::HashSet<String> =
            std::collections::HashSet::new();
        // Minimal valid 1x1 steel-blue PNG poster for embedded audio shapes when no explicit poster image is provided
        const DEFAULT_AUDIO_POSTER_PNG: &[u8] = &[
            0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48,
            0x44, 0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x02, 0x00, 0x00,
            0x00, 0x90, 0x77, 0x53, 0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41, 0x54, 0x08,
            0xD7, 0x63, 0x28, 0x58, 0xB8, 0x00, 0x00, 0x01, 0x35, 0x00, 0xD3, 0x1C, 0x07, 0x38,
            0xEA, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
        ];
        for (idx, slide) in deck.slides.iter().enumerate() {
            let snum = idx + 1;
            let layout = layout_for(slide, &design).trim_start_matches("ppt/");
            let mut srels = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../{layout}"/>"#
            );
            let mut next_rid = 2u32;
            if !slide.notes.trim().is_empty() {
                let rid = format!("rId{next_rid}");
                next_rid += 1;
                srels.push_str(&format!(
                    r#"<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide{snum}.xml"/>"#
                ));
                let notes_xml = format!(
                    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
  <p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>
  <p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{}</p:txBody></p:sp>
  </p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:notes>"#,
                    clean(&slide.notes)
                        .split('\n')
                        .map(|l| format!("<a:p><a:r><a:t>{}</a:t></a:r></a:p>", xml_escape(l)))
                        .collect::<String>()
                );
                zip.start_file(format!("ppt/notesSlides/notesSlide{snum}.xml"), opts)
                    .map_err(|e| e.to_string())?;
                zip.write_all(notes_xml.as_bytes())
                    .map_err(|e| e.to_string())?;
                zip.start_file(
                    format!("ppt/notesSlides/_rels/notesSlide{snum}.xml.rels"),
                    opts,
                )
                .map_err(|e| e.to_string())?;
                zip.write_all(
                    format!(
                        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="../notesMasters/notesMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide{snum}.xml"/>
</Relationships>"#
                    )
                    .as_bytes(),
                )
                .map_err(|e| e.to_string())?;
            }

            let bg_hex = slide.bg_color.trim_start_matches('#');
            let bg_end_hex = slide.bg_gradient_end.trim().trim_start_matches('#');
            let bg_pat_prst = slide.bg_pattern.trim();
            let bg_image = Path::new(slide.bg_image_name.trim())
                .file_name()
                .and_then(|f| f.to_str())
                .filter(|f| deck.media.contains_key(*f));
            let follows_design = !slide.source_bg_key.is_empty()
                && slide.source_bg_key == slide.bg_key()
                && design
                    .iter()
                    .any(|p| p.path == slide.source_layout && p.path.ends_with(layout));
            let bg_fill_xml = if let (Some(file), false) = (bg_image, follows_design) {
                let rid = format!("rId{next_rid}");
                next_rid += 1;
                srels.push_str(&format!(
                    r#"<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/{}"/>"#,
                    xml_escape(file)
                ));
                format!(
                    r#"<a:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>"#
                )
            } else if !bg_pat_prst.is_empty() {
                let pfg = slide.bg_pattern_fg.trim().trim_start_matches('#');
                let pbg = slide.bg_pattern_bg.trim().trim_start_matches('#');
                let fg_use = if pfg.is_empty() { "185ABD" } else { pfg };
                let bg_use = if pbg.is_empty() { bg_hex } else { pbg };
                format!(
                    r#"<a:pattFill prst="{}"><a:fgClr><a:srgbClr val="{}"/></a:fgClr><a:bgClr><a:srgbClr val="{}"/></a:bgClr></a:pattFill>"#,
                    xml_escape(bg_pat_prst),
                    xml_escape(fg_use),
                    xml_escape(bg_use)
                )
            } else if !bg_end_hex.is_empty() && !bg_end_hex.eq_ignore_ascii_case(bg_hex) {
                let ang_units =
                    (slide.bg_gradient_angle_deg.rem_euclid(360.0) * 60000.0).round() as u32;
                format!(
                    r#"<a:gradFill flip="none" rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="{}"/></a:gs><a:gs pos="100000"><a:srgbClr val="{}"/></a:gs></a:gsLst><a:lin ang="{ang_units}" scaled="1"/><a:tileRect/></a:gradFill>"#,
                    xml_escape(bg_hex),
                    xml_escape(bg_end_hex)
                )
            } else {
                format!(
                    r#"<a:solidFill><a:srgbClr val="{}"/></a:solidFill>"#,
                    xml_escape(bg_hex)
                )
            };
            let bg_xml = if follows_design {
                String::new()
            } else {
                format!("<p:bg><p:bgPr>{bg_fill_xml}<a:effectLst/></p:bgPr></p:bg>")
            };
            let show_attr = if slide.hidden { r#" show="0""# } else { "" };
            let master_sp_attr = if slide.hide_master_shapes {
                r#" showMasterSp="0""#
            } else {
                ""
            };
            let mut sxml = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"{show_attr}{master_sp_attr}>
  <p:cSld>{bg_xml}
  <p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>"#
            );

            let mut animated_entries: Vec<TimingEntry<'_>> = Vec::new();
            let mut audio_media_entries: Vec<(usize, u32, bool)> = Vec::new();
            let mut el_id_to_spid: HashMap<String, usize> = HashMap::new();
            for (ei_map, el_map) in slide.elements.iter().enumerate() {
                if !el_map.id.trim().is_empty() {
                    el_id_to_spid.insert(el_map.id.trim().to_string(), ei_map + 2);
                }
            }
            let tree_start = sxml.len();
            let mut starts: Vec<usize> = Vec::with_capacity(slide.elements.len());
            for (eidx, el) in slide.elements.iter().enumerate() {
                starts.push(sxml.len());
                let sp_id = eidx + 2;
                let sp_name = if el.name.trim().is_empty() {
                    let kind = match el.kind.as_str() {
                        "image" => "Picture",
                        "table" => "Table",
                        "chart" => "Chart",
                        k if k == "line" || k.starts_with("connector") => "Connector",
                        _ => "Shape",
                    };
                    format!("{kind} {sp_id}")
                } else {
                    xml_escape(el.name.trim())
                };
                let anim_clean = el.animation.trim();
                if matches!(
                    anim_clean,
                    "fade" | "fly" | "zoom" | "motion" | "spin" | "grow_shrink" | "fill_color"
                ) {
                    animated_entries.push(TimingEntry {
                        sp_id,
                        anim: anim_clean,
                        repeat_cnt: el.animation_repeat_count,
                        auto_rev: el.animation_auto_reverse,
                        motion_path: el.animation_motion_path.as_str(),
                        anim_color: el.animation_color.as_str(),
                        scale_pct: el.animation_scale_pct,
                        spin_deg: el.animation_spin_deg,
                    });
                }
                if let Some(object) = &objects[idx][eidx] {
                    object_seq += 1;
                    let count = deck.slides.len();
                    let written = object.write(object_seq, el, sp_id, &mut next_rid, count);
                    let (xml, rels, files) =
                        written.ok_or_else(|| format!("cannot write object {}", el.name))?;
                    sxml.push_str(&xml);
                    srels.push_str(&rels);
                    for (path, data) in files {
                        zip.start_file(path, opts).map_err(|e| e.to_string())?;
                        zip.write_all(&data).map_err(|e| e.to_string())?;
                    }
                    continue;
                }
                let x = (el.x_pt * EMU_PER_PT).round() as i64;
                let y = (el.y_pt * EMU_PER_PT).round() as i64;
                // A straight line may have no height or no width
                let is_line = el.kind == "line" || el.kind.contains("onnector");
                let min_size = if is_line { 0.0 } else { 10.0 };
                let w = (el.w_pt.max(min_size) * EMU_PER_PT).round() as i64;
                let h = (el.h_pt.max(min_size) * EMU_PER_PT).round() as i64;
                let rot_attr = if el.rotation_deg.abs() > 0.01 {
                    let rot_units = (el.rotation_deg * 60000.0).round() as i64;
                    format!(r#" rot="{rot_units}""#)
                } else {
                    String::new()
                };
                let mut flip_attr = String::new();
                if el.flip_h {
                    flip_attr.push_str(r#" flipH="1""#);
                }
                if el.flip_v {
                    flip_attr.push_str(r#" flipV="1""#);
                }
                let descr_attr = {
                    let alt_t = el.alt_text.trim();
                    if alt_t.is_empty() {
                        String::new()
                    } else {
                        format!(r#" descr="{}""#, xml_escape(alt_t))
                    }
                };
                let click_tip_attr = if !el.click_tooltip.trim().is_empty() {
                    format!(r#" tooltip="{}""#, xml_escape(el.click_tooltip.trim()))
                } else {
                    String::new()
                };
                let ca = el.click_action.trim();
                let mut hlink_child = if matches!(
                    ca,
                    "nextslide" | "previousslide" | "firstslide" | "lastslide" | "endshow"
                ) {
                    format!(
                        r#"<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump={ca}"{click_tip_attr}/>"#
                    )
                } else if !el.hyperlink.trim().is_empty() {
                    let hl_trim = el.hyperlink.trim();
                    let hrid = format!("rId{next_rid}");
                    next_rid += 1;
                    if let Some(slide_num) = parse_internal_slide_jump_num(hl_trim) {
                        let clamped = slide_num.min(deck.slides.len().max(1) as u32).max(1);
                        srels.push_str(&format!(
                            r#"<Relationship Id="{hrid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide{clamped}.xml"/>"#
                        ));
                        format!(
                            r#"<a:hlinkClick r:id="{hrid}" action="ppaction://hlinksldjump"{click_tip_attr}/>"#
                        )
                    } else {
                        srels.push_str(&format!(
                            r#"<Relationship Id="{hrid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{}" TargetMode="External"/>"#,
                            xml_escape(hl_trim)
                        ));
                        format!(r#"<a:hlinkClick r:id="{hrid}"{click_tip_attr}/>"#)
                    }
                } else {
                    String::new()
                };
                if !el.hover_action.trim().is_empty() {
                    let ha = el.hover_action.trim();
                    let tip_attr = if !el.hover_tooltip.trim().is_empty() {
                        format!(r#" tooltip="{}""#, xml_escape(el.hover_tooltip.trim()))
                    } else {
                        String::new()
                    };
                    if matches!(
                        ha,
                        "nextslide" | "previousslide" | "firstslide" | "lastslide" | "endshow"
                    ) {
                        hlink_child.push_str(&format!(
                            r#"<a:hlinkHover r:id="" action="ppaction://hlinkshowjump?jump={ha}"{tip_attr}/>"#
                        ));
                    } else if let Some(slide_num) = parse_internal_slide_jump_num(ha) {
                        let hrid = format!("rId{next_rid}");
                        next_rid += 1;
                        let clamped = slide_num.min(deck.slides.len().max(1) as u32).max(1);
                        srels.push_str(&format!(
                            r#"<Relationship Id="{hrid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide{clamped}.xml"/>"#
                        ));
                        hlink_child.push_str(&format!(
                            r#"<a:hlinkHover r:id="{hrid}" action="ppaction://hlinksldjump"{tip_attr}/>"#
                        ));
                    } else {
                        let hrid = format!("rId{next_rid}");
                        next_rid += 1;
                        srels.push_str(&format!(
                            r#"<Relationship Id="{hrid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{}" TargetMode="External"/>"#,
                            xml_escape(ha)
                        ));
                        hlink_child
                            .push_str(&format!(r#"<a:hlinkHover r:id="{hrid}"{tip_attr}/>"#));
                    }
                }

                let hidden_attr = if el.hidden { r#" hidden="1""# } else { "" };
                if el.kind == "audio" && !el.audio_name.trim().is_empty() {
                    let safe_audio = Path::new(el.audio_name.trim())
                        .file_name()
                        .and_then(|s| s.to_str())
                        .unwrap_or("audio.wav");
                    let poster_name = if !el.image_name.trim().is_empty() {
                        Path::new(el.image_name.trim())
                            .file_name()
                            .and_then(|s| s.to_str())
                            .unwrap_or("hms_audio_poster.png")
                            .to_string()
                    } else {
                        "hms_audio_poster.png".to_string()
                    };
                    if !deck.media.contains_key(&poster_name)
                        && !auto_written_posters.contains(&poster_name)
                    {
                        zip.start_file(format!("ppt/media/{poster_name}"), opts)
                            .map_err(|e| e.to_string())?;
                        zip.write_all(DEFAULT_AUDIO_POSTER_PNG)
                            .map_err(|e| e.to_string())?;
                        auto_written_posters.insert(poster_name.clone());
                    }
                    let rid_audio = format!("rId{next_rid}");
                    next_rid += 1;
                    let rid_media = format!("rId{next_rid}");
                    next_rid += 1;
                    let rid_img = format!("rId{next_rid}");
                    next_rid += 1;
                    srels.push_str(&format!(
                        r#"<Relationship Id="{rid_audio}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio" Target="../media/{safe_audio}"/><Relationship Id="{rid_media}" Type="http://schemas.microsoft.com/office/2007/relationships/media" Target="../media/{safe_audio}"/><Relationship Id="{rid_img}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/{poster_name}"/>"#
                    ));
                    let disp_name = Path::new(safe_audio)
                        .file_stem()
                        .and_then(|s| s.to_str())
                        .unwrap_or("Audio");
                    sxml.push_str(&format!(
                        r#"<p:pic><p:nvPicPr><p:cNvPr id="{sp_id}" name="{}"{descr_attr}{hidden_attr}><a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr><a:audioFile r:link="{rid_audio}"/><p:extLst><p:ext uri="{{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}}"><p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="{rid_media}"/></p:ext></p:extLst></p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="{rid_img}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm{rot_attr}{flip_attr}><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#,
                        xml_escape(disp_name)
                    ));
                    let vol = if el.audio_volume_pct > 0 {
                        el.audio_volume_pct.min(100)
                    } else {
                        80
                    };
                    audio_media_entries.push((sp_id, vol, el.audio_auto_play));
                    continue;
                }
                if el.kind == "image" && !el.image_name.is_empty() {
                    let rid = format!("rId{next_rid}");
                    next_rid += 1;
                    let safe = Path::new(&el.image_name)
                        .file_name()
                        .and_then(|s| s.to_str())
                        .unwrap_or("image.png");
                    srels.push_str(&format!(
                        r#"<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/{safe}"/>"#
                    ));
                    let pic_cnv = if hlink_child.is_empty() {
                        format!(
                            r#"<p:cNvPr id="{sp_id}" name="{sp_name}"{descr_attr}{hidden_attr}/>"#
                        )
                    } else {
                        format!(
                            r#"<p:cNvPr id="{sp_id}" name="{sp_name}"{descr_attr}{hidden_attr}>{hlink_child}</p:cNvPr>"#
                        )
                    };
                    let cnv_pic_pr = if el.lock_aspect_ratio {
                        r#"<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>"#
                    } else {
                        "<p:cNvPicPr/>"
                    };
                    let mut crop_attrs = String::new();
                    if el.crop_left > 0.0001 {
                        crop_attrs.push_str(&format!(
                            r#" l="{}""#,
                            (el.crop_left.clamp(0.0, 0.49) * 100000.0).round() as i64
                        ));
                    }
                    if el.crop_top > 0.0001 {
                        crop_attrs.push_str(&format!(
                            r#" t="{}""#,
                            (el.crop_top.clamp(0.0, 0.49) * 100000.0).round() as i64
                        ));
                    }
                    if el.crop_right > 0.0001 {
                        crop_attrs.push_str(&format!(
                            r#" r="{}""#,
                            (el.crop_right.clamp(0.0, 0.49) * 100000.0).round() as i64
                        ));
                    }
                    if el.crop_bottom > 0.0001 {
                        crop_attrs.push_str(&format!(
                            r#" b="{}""#,
                            (el.crop_bottom.clamp(0.0, 0.49) * 100000.0).round() as i64
                        ));
                    }
                    let src_rect_xml = if crop_attrs.is_empty() {
                        String::new()
                    } else {
                        format!("<a:srcRect{crop_attrs}/>")
                    };
                    let mut blip_fx = String::new();
                    if el.img_alpha_pct > 0.05 && el.img_alpha_pct < 99.95 {
                        let amt = (el.img_alpha_pct.clamp(1.0, 100.0) * 1000.0).round() as u32;
                        blip_fx.push_str(&format!(r#"<a:alphaModFix amt="{amt}"/>"#));
                    }
                    if el.img_bilevel_thresh > 0 {
                        let th = el.img_bilevel_thresh.clamp(1, 100) * 1000;
                        blip_fx.push_str(&format!(r#"<a:biLevel thresh="{th}"/>"#));
                    }
                    if el.img_blur_pt > 0.05 {
                        let rad = (el.img_blur_pt.clamp(0.5, 100.0) * EMU_PER_PT).round() as i64;
                        blip_fx.push_str(&format!(r#"<a:blur rad="{rad}"/>"#));
                    }
                    let tc_clean = el.img_transparent_color.trim().trim_start_matches('#');
                    if tc_clean.len() == 6 && tc_clean.chars().all(|c| c.is_ascii_hexdigit()) {
                        let up = tc_clean.to_ascii_uppercase();
                        blip_fx.push_str(&format!(
                            r#"<a:clrChange><a:clrFrom><a:srgbClr val="{up}"/></a:clrFrom><a:clrTo><a:srgbClr val="{up}"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange>"#
                        ));
                    }
                    let cr_from = el.img_clr_repl_from.trim().trim_start_matches('#');
                    let cr_to = el.img_clr_repl_to.trim().trim_start_matches('#');
                    if cr_from.len() == 6
                        && cr_from.chars().all(|c| c.is_ascii_hexdigit())
                        && cr_to.len() == 6
                        && cr_to.chars().all(|c| c.is_ascii_hexdigit())
                    {
                        blip_fx.push_str(&format!(
                            r#"<a:clrChange><a:clrFrom><a:srgbClr val="{}"/></a:clrFrom><a:clrTo><a:srgbClr val="{}"/></a:clrTo></a:clrChange>"#,
                            cr_from.to_ascii_uppercase(),
                            cr_to.to_ascii_uppercase()
                        ));
                    }
                    let dt_dark = el.img_duotone_dark.trim().trim_start_matches('#');
                    let dt_light = el.img_duotone_light.trim().trim_start_matches('#');
                    if dt_dark.len() == 6
                        && dt_dark.chars().all(|c| c.is_ascii_hexdigit())
                        && dt_light.len() == 6
                        && dt_light.chars().all(|c| c.is_ascii_hexdigit())
                    {
                        blip_fx.push_str(&format!(
                            r#"<a:duotone><a:srgbClr val="{}"/><a:srgbClr val="{}"/></a:duotone>"#,
                            dt_dark.to_ascii_uppercase(),
                            dt_light.to_ascii_uppercase()
                        ));
                    }
                    if el.img_grayscale {
                        blip_fx.push_str("<a:grayscl/>");
                    }
                    if el.img_brightness_pct != 0 || el.img_contrast_pct != 0 {
                        let mut lum_attrs = String::new();
                        if el.img_brightness_pct != 0 {
                            let bv = el.img_brightness_pct.clamp(-100, 100) * 1000;
                            lum_attrs.push_str(&format!(r#" bright="{bv}""#));
                        }
                        if el.img_contrast_pct != 0 {
                            let cv = el.img_contrast_pct.clamp(-100, 100) * 1000;
                            lum_attrs.push_str(&format!(r#" contrast="{cv}""#));
                        }
                        blip_fx.push_str(&format!("<a:lum{lum_attrs}/>"));
                    }
                    let blip_xml = if blip_fx.is_empty() {
                        format!(r#"<a:blip r:embed="{rid}"/>"#)
                    } else {
                        format!(r#"<a:blip r:embed="{rid}">{blip_fx}</a:blip>"#)
                    };
                    let pic_ln_xml = if !el.stroke_color.trim().is_empty() {
                        let lw = (el.stroke_pt.max(0.5) * EMU_PER_PT).round() as i64;
                        let scol = el.stroke_color.trim().trim_start_matches('#');
                        let dash_xml = if !el.stroke_custom_dash.is_empty() {
                            let mut ds = String::from("<a:custDash>");
                            for &(d_pct, sp_pct) in &el.stroke_custom_dash {
                                ds.push_str(&format!(
                                    r#"<a:ds d="{}" sp="{}"/>"#,
                                    d_pct.max(1) * 1000,
                                    sp_pct.max(1) * 1000
                                ));
                            }
                            ds.push_str("</a:custDash>");
                            ds
                        } else {
                            match el.stroke_dash.as_str() {
                                "dash" => r#"<a:prstDash val="dash"/>"#.to_string(),
                                "dot" => r#"<a:prstDash val="sysDot"/>"#.to_string(),
                                _ => String::new(),
                            }
                        };
                        let cap_attr = match el.stroke_cap.trim() {
                            "flat" => r#" cap="flat""#,
                            "rnd" => r#" cap="rnd""#,
                            "sq" => r#" cap="sq""#,
                            _ => "",
                        };
                        let cmpd_attr = match el.stroke_compound.trim() {
                            "sng" => r#" cmpd="sng""#,
                            "dbl" => r#" cmpd="dbl""#,
                            "thickThin" => r#" cmpd="thickThin""#,
                            "thinThick" => r#" cmpd="thinThick""#,
                            "tri" => r#" cmpd="tri""#,
                            _ => "",
                        };
                        let join_xml = match el.stroke_join.trim() {
                            "round" => "<a:round/>",
                            "bevel" => "<a:bevel/>",
                            "miter" => r#"<a:miter lim="800000"/>"#,
                            _ => "",
                        };
                        format!(
                            r#"<a:ln w="{lw}"{cap_attr}{cmpd_attr}><a:solidFill><a:srgbClr val="{}"/></a:solidFill>{dash_xml}{join_xml}</a:ln>"#,
                            xml_escape(scol)
                        )
                    } else {
                        String::new()
                    };
                    let mut pic_eff = String::new();
                    if el.glow_radius_pt > 0.05 && !el.glow_color.trim().is_empty() {
                        let g_rad =
                            (el.glow_radius_pt.clamp(0.5, 64.0) * EMU_PER_PT).round() as i64;
                        let g_hex = el.glow_color.trim().trim_start_matches('#');
                        pic_eff.push_str(&format!(
                            r#"<a:glow rad="{g_rad}"><a:srgbClr val="{}"><a:alpha val="60000"/></a:srgbClr></a:glow>"#,
                            xml_escape(g_hex)
                        ));
                    }
                    if el.inner_shadow {
                        pic_eff.push_str(
                            r#"<a:innerShdw blurRad="63500" dist="35921" dir="2700000"><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:innerShdw>"#,
                        );
                    }
                    if el.shadow {
                        pic_eff.push_str(
                            r#"<a:outerShdw blurRad="63500" dist="37357" dir="2700000" rotWithShape="0"><a:scrgbClr r="0" g="0" b="0"><a:alpha val="38000"/></a:scrgbClr></a:outerShdw>"#,
                        );
                    }
                    if !el.preset_shadow.trim().is_empty() {
                        let ps_name = el.preset_shadow.trim();
                        let ps_col = {
                            let c = el.preset_shadow_color.trim().trim_start_matches('#');
                            if c.len() == 6 && c.chars().all(|ch| ch.is_ascii_hexdigit()) {
                                c.to_ascii_uppercase()
                            } else {
                                "000000".to_string()
                            }
                        };
                        pic_eff.push_str(&format!(
                            r#"<a:prstShdw prst="{}" dist="38100" dir="2700000"><a:srgbClr val="{ps_col}"><a:alpha val="45000"/></a:srgbClr></a:prstShdw>"#,
                            xml_escape(ps_name)
                        ));
                    }
                    if el.reflection {
                        pic_eff.push_str(
                            r#"<a:reflection blurRad="6350" stA="52000" endA="300" endPos="35000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>"#,
                        );
                    }
                    if el.soft_edge_pt > 0.05 {
                        let se_rad = (el.soft_edge_pt.clamp(0.5, 64.0) * EMU_PER_PT).round() as i64;
                        pic_eff.push_str(&format!(r#"<a:softEdge rad="{se_rad}"/>"#));
                    }
                    let pic_eff_xml = if pic_eff.is_empty() {
                        String::new()
                    } else {
                        format!("<a:effectLst>{pic_eff}</a:effectLst>")
                    };
                    sxml.push_str(&format!(
                        r#"<p:pic><p:nvPicPr>{pic_cnv}{cnv_pic_pr}<p:nvPr/></p:nvPicPr><p:blipFill>{blip_xml}{src_rect_xml}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm{rot_attr}{flip_attr}><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{pic_ln_xml}{pic_eff_xml}</p:spPr></p:pic>"#
                    ));
                    continue;
                }

                if el.kind == "table" && !el.table_rows.is_empty() {
                    let ncols = el
                        .table_rows
                        .iter()
                        .map(|r| r.len())
                        .max()
                        .unwrap_or(1)
                        .max(1);
                    let col_w = w / (ncols as i64);
                    let row_h = (h / (el.table_rows.len().max(1) as i64)).max(320000);
                    let tbl_fc_attr = if el.table_first_col {
                        r#" firstCol="1""#
                    } else {
                        ""
                    };
                    let tbl_lr_attr = if el.table_last_row {
                        r#" lastRow="1""#
                    } else {
                        ""
                    };
                    let tbl_lc_attr = if el.table_last_col {
                        r#" lastCol="1""#
                    } else {
                        ""
                    };
                    let tbl_bc_attr = if el.table_band_col {
                        r#" bandCol="1""#
                    } else {
                        ""
                    };
                    let tbl_pr_xml = if !el.table_style_id.trim().is_empty() {
                        format!(
                            r#"<a:tblPr firstRow="1"{tbl_fc_attr}{tbl_lr_attr}{tbl_lc_attr} bandRow="1"{tbl_bc_attr}><a:tableStyleId>{}</a:tableStyleId></a:tblPr>"#,
                            xml_escape(el.table_style_id.trim())
                        )
                    } else {
                        format!(
                            r#"<a:tblPr firstRow="1"{tbl_fc_attr}{tbl_lr_attr}{tbl_lc_attr} bandRow="1"{tbl_bc_attr}/>"#
                        )
                    };
                    sxml.push_str(&format!(
                        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{sp_id}" name="{sp_name}"{descr_attr}{hidden_attr}/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm{rot_attr}><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>{tbl_pr_xml}<a:tblGrid>"#
                    ));
                    // Stored widths are scaled, because the table may have been resized since
                    let widths = &el.table_col_widths_pt;
                    let total: f64 = widths.iter().sum();
                    for col in 0..ncols {
                        let col_w = if widths.len() == ncols && total > 0.0 {
                            (widths[col] / total * w as f64).round() as i64
                        } else {
                            col_w
                        };
                        sxml.push_str(&format!(r#"<a:gridCol w="{col_w}"/>"#));
                    }
                    sxml.push_str("</a:tblGrid>");
                    let nrows = el.table_rows.len();
                    let mut merge_spans: HashMap<(usize, usize), (usize, usize)> = HashMap::new();
                    let mut covered_flags: HashMap<(usize, usize), (bool, bool)> = HashMap::new();
                    for m in &el.table_merges {
                        let rs = m.row_span.max(1).min(nrows.saturating_sub(m.row));
                        let cs = m.col_span.max(1).min(ncols.saturating_sub(m.col));
                        if m.row < nrows && m.col < ncols && (rs > 1 || cs > 1) {
                            merge_spans.insert((m.row, m.col), (rs, cs));
                            for rr in m.row..(m.row + rs) {
                                for cc in m.col..(m.col + cs) {
                                    if rr == m.row && cc == m.col {
                                        continue;
                                    }
                                    let entry =
                                        covered_flags.entry((rr, cc)).or_insert((false, false));
                                    if cc > m.col {
                                        entry.0 = true;
                                    }
                                    if rr > m.row {
                                        entry.1 = true;
                                    }
                                }
                            }
                        }
                    }
                    let mut style_map: HashMap<(usize, usize), &PptTableCellStyle> = HashMap::new();
                    for cs in &el.table_cell_styles {
                        style_map.insert((cs.row, cs.col), cs);
                    }
                    for (r_i, row) in el.table_rows.iter().enumerate() {
                        sxml.push_str(&format!(r#"<a:tr h="{row_h}">"#));
                        let is_hdr = r_i == 0;
                        let def_fill = if is_hdr {
                            "C43E1C"
                        } else if r_i % 2 == 1 {
                            "F8FAFC"
                        } else {
                            "FFFFFF"
                        };
                        let def_txt = if is_hdr { "FFFFFF" } else { "1F1F1F" };
                        for c_i in 0..ncols {
                            if let Some(&(hm, vm)) = covered_flags.get(&(r_i, c_i)) {
                                let hm_attr = if hm { r#" hMerge="1""# } else { "" };
                                let vm_attr = if vm { r#" vMerge="1""# } else { "" };
                                sxml.push_str(&format!(
                                    r#"<a:tc{hm_attr}{vm_attr}><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="vi-VN"/></a:p></a:txBody><a:tcPr/></a:tc>"#
                                ));
                                continue;
                            }
                            let span_attrs = if let Some(&(rs, cs)) = merge_spans.get(&(r_i, c_i)) {
                                let mut sa = String::new();
                                if cs > 1 {
                                    sa.push_str(&format!(r#" gridSpan="{cs}""#));
                                }
                                if rs > 1 {
                                    sa.push_str(&format!(r#" rowSpan="{rs}""#));
                                }
                                sa
                            } else {
                                String::new()
                            };
                            let st_opt = style_map.get(&(r_i, c_i)).copied();
                            let cell_fill = st_opt
                                .map(|s| s.fill_color.trim().trim_start_matches('#'))
                                .filter(|h| {
                                    h.len() == 6 && h.chars().all(|c| c.is_ascii_hexdigit())
                                })
                                .map(|h| h.to_ascii_uppercase())
                                .unwrap_or_else(|| def_fill.to_string());
                            let txt_hex = st_opt
                                .map(|s| s.text_color.trim().trim_start_matches('#'))
                                .filter(|h| {
                                    h.len() == 6 && h.chars().all(|c| c.is_ascii_hexdigit())
                                })
                                .map(|h| h.to_ascii_uppercase())
                                .unwrap_or_else(|| def_txt.to_string());
                            let cell_bold = st_opt.and_then(|s| s.bold).unwrap_or(is_hdr);
                            let b_attr_t = if cell_bold { r#" b="1""# } else { "" };
                            let ppr_t = match st_opt.map(|s| s.align.trim()).unwrap_or("") {
                                "center" | "ctr" => r#"<a:pPr algn="ctr"/>"#,
                                "right" | "r" => r#"<a:pPr algn="r"/>"#,
                                "left" | "l" => r#"<a:pPr algn="l"/>"#,
                                _ => "",
                            };
                            let val = row.get(c_i).map(String::as_str).unwrap_or("");
                            let diag_w_emu = st_opt
                                .map(|s| {
                                    if s.diag_width_pt > 0.05 {
                                        s.diag_width_pt
                                    } else {
                                        1.5
                                    }
                                })
                                .unwrap_or(1.5);
                            let diag_w = (diag_w_emu * EMU_PER_PT).round() as i64;
                            let diag_down_xml = st_opt
                                .map(|s| s.diag_down_color.trim().trim_start_matches('#'))
                                .filter(|h| h.len() == 6 && h.chars().all(|c| c.is_ascii_hexdigit()))
                                .map(|h| {
                                    format!(
                                        r#"<a:lnTlToBr w="{diag_w}" cmpd="sng"><a:solidFill><a:srgbClr val="{}"/></a:solidFill><a:prstDash val="solid"/></a:lnTlToBr>"#,
                                        h.to_ascii_uppercase()
                                    )
                                })
                                .unwrap_or_default();
                            let diag_up_xml = st_opt
                                .map(|s| s.diag_up_color.trim().trim_start_matches('#'))
                                .filter(|h| h.len() == 6 && h.chars().all(|c| c.is_ascii_hexdigit()))
                                .map(|h| {
                                    format!(
                                        r#"<a:lnBlToTr w="{diag_w}" cmpd="sng"><a:solidFill><a:srgbClr val="{}"/></a:solidFill><a:prstDash val="solid"/></a:lnBlToTr>"#,
                                        h.to_ascii_uppercase()
                                    )
                                })
                                .unwrap_or_default();
                            let from_style = el.table_look_from_style;
                            let own = |f: fn(&PptTableCellStyle) -> bool| st_opt.is_some_and(f);
                            let txt_fill = if from_style && !own(|s| !s.text_color.is_empty()) {
                                String::new()
                            } else {
                                format!(
                                    r#"<a:solidFill><a:srgbClr val="{txt_hex}"/></a:solidFill>"#
                                )
                            };
                            let fill = if from_style && !own(|s| !s.fill_color.is_empty()) {
                                String::new()
                            } else {
                                format!(
                                    r#"<a:solidFill><a:srgbClr val="{cell_fill}"/></a:solidFill>"#
                                )
                            };
                            let b_attr_t = if from_style && !own(|s| s.bold.is_some()) {
                                ""
                            } else {
                                b_attr_t
                            };
                            let sz_attr = match st_opt.map_or(0.0, |s| s.font_size_pt) {
                                pt if pt > 0.0 => format!(r#" sz="{}""#, (pt * 100.0).round()),
                                _ if from_style => String::new(),
                                _ => r#" sz="1400""#.to_string(),
                            };
                            let (anchor, borders) = if from_style {
                                ("", String::new())
                            } else {
                                let side = |tag| {
                                    format!(
                                        r#"<a:{tag} w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:{tag}>"#
                                    )
                                };
                                (
                                    r#" anchor="ctr""#,
                                    ["lnL", "lnR", "lnT", "lnB"].map(side).concat(),
                                )
                            };
                            let paras: String = val
                                .split('\n')
                                .map(|line| {
                                    format!(
                                        r#"<a:p>{ppr_t}<a:r><a:rPr lang="vi-VN"{sz_attr}{b_attr_t}>{txt_fill}</a:rPr><a:t>{}</a:t></a:r></a:p>"#,
                                        xml_escape(line)
                                    )
                                })
                                .collect();
                            sxml.push_str(&format!(
                                r#"<a:tc{span_attrs}><a:txBody><a:bodyPr/><a:lstStyle/>{paras}</a:txBody><a:tcPr{anchor}>{borders}{diag_down_xml}{diag_up_xml}{fill}</a:tcPr></a:tc>"#
                            ));
                        }
                        sxml.push_str("</a:tr>");
                    }
                    sxml.push_str("</a:tbl></a:graphicData></a:graphic></p:graphicFrame>");
                    continue;
                }

                if el.kind == "chart" {
                    if let Some(ref cdata) = el.chart {
                        chart_seq += 1;
                        let crid = format!("rId{next_rid}");
                        next_rid += 1;
                        srels.push_str(&format!(
                            r#"<Relationship Id="{crid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart{chart_seq}.xml"/>"#
                        ));
                        let ch_xml = build_chart_xml(cdata);
                        zip.start_file(format!("ppt/charts/chart{chart_seq}.xml"), opts)
                            .map_err(|e| e.to_string())?;
                        zip.write_all(ch_xml.as_bytes())
                            .map_err(|e| e.to_string())?;
                        let emb_name = if chart_seq == 1 {
                            "Microsoft_Excel_Worksheet.xlsx".to_string()
                        } else {
                            format!("Microsoft_Excel_Worksheet{}.xlsx", chart_seq - 1)
                        };
                        let ch_rels = format!(
                            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle" Target="style{chart_seq}.xml"/><Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2011/relationships/chartColorStyle" Target="colors{chart_seq}.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/{emb_name}"/></Relationships>"#
                        );
                        zip.start_file(format!("ppt/charts/_rels/chart{chart_seq}.xml.rels"), opts)
                            .map_err(|e| e.to_string())?;
                        zip.write_all(ch_rels.as_bytes())
                            .map_err(|e| e.to_string())?;
                        zip.start_file(format!("ppt/charts/style{chart_seq}.xml"), opts)
                            .map_err(|e| e.to_string())?;
                        zip.write_all(DEFAULT_CHART_STYLE_XML.as_bytes())
                            .map_err(|e| e.to_string())?;
                        zip.start_file(format!("ppt/charts/colors{chart_seq}.xml"), opts)
                            .map_err(|e| e.to_string())?;
                        zip.write_all(DEFAULT_CHART_COLORS_XML.as_bytes())
                            .map_err(|e| e.to_string())?;
                        let emb_xlsx = build_embedded_chart_xlsx(cdata, false)?;
                        zip.start_file(format!("ppt/embeddings/{emb_name}"), opts)
                            .map_err(|e| e.to_string())?;
                        zip.write_all(&emb_xlsx).map_err(|e| e.to_string())?;
                        sxml.push_str(&format!(
                            r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{sp_id}" name="{sp_name}"{descr_attr}{hidden_attr}/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm{rot_attr}><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="{crid}"/></a:graphicData></a:graphic></p:graphicFrame>"#
                        ));
                        continue;
                    }
                }

                let mut cnv_cxn_inner = String::new();
                if !el.start_conn_id.trim().is_empty() || !el.end_conn_id.trim().is_empty() {
                    cnv_cxn_inner.push_str("<a:cxnSpLocks/>");
                }
                if !el.start_conn_id.trim().is_empty() {
                    let sid_str = el_id_to_spid
                        .get(el.start_conn_id.trim())
                        .map(|v| v.to_string())
                        .unwrap_or_else(|| el.start_conn_id.trim().to_string());
                    cnv_cxn_inner.push_str(&format!(
                        r#"<a:stCxn id="{}" idx="{}"/>"#,
                        xml_escape(&sid_str),
                        el.start_conn_idx
                    ));
                }
                if !el.end_conn_id.trim().is_empty() {
                    let eid_str = el_id_to_spid
                        .get(el.end_conn_id.trim())
                        .map(|v| v.to_string())
                        .unwrap_or_else(|| el.end_conn_id.trim().to_string());
                    cnv_cxn_inner.push_str(&format!(
                        r#"<a:endCxn id="{}" idx="{}"/>"#,
                        xml_escape(&eid_str),
                        el.end_conn_idx
                    ));
                }
                let cnv_cxn_xml = if cnv_cxn_inner.is_empty() {
                    "<p:cNvCxnSpPr/>".to_string()
                } else {
                    format!("<p:cNvCxnSpPr>{cnv_cxn_inner}</p:cNvCxnSpPr>")
                };
                // The rest of a connector from a file is written like a shape
                let geom = Node::parse(&el.connector).filter(|g| {
                    let prst = g.attr("prst").unwrap_or("").to_string();
                    kind_of_preset(prst) == el.kind
                });
                if geom.is_none()
                    && matches!(
                        el.kind.as_str(),
                        "connector_elbow"
                            | "bentConnector3"
                            | "connector_curved"
                            | "curvedConnector3"
                            | "connector_straight"
                            | "straightConnector1"
                    )
                {
                    let cxn_prst = match el.kind.as_str() {
                        "connector_curved" | "curvedConnector3" => "curvedConnector3",
                        "connector_straight" | "straightConnector1" => "straightConnector1",
                        _ => "bentConnector3",
                    };
                    let cxn_lw = (width_or(el.stroke_pt, 1.5) * EMU_PER_PT).round() as i64;
                    let cxn_col = {
                        let c = el.stroke_color.trim().trim_start_matches('#');
                        if c.len() == 6 && c.chars().all(|ch| ch.is_ascii_hexdigit()) {
                            c.to_ascii_uppercase()
                        } else {
                            "185ABD".to_string()
                        }
                    };
                    let cxn_dash = match el.stroke_dash.trim() {
                        "dash" => r#"<a:prstDash val="dash"/>"#,
                        "dot" => r#"<a:prstDash val="sysDot"/>"#,
                        _ => "",
                    };
                    let mut cxn_arr = String::new();
                    if el.start_arrow || !el.start_arrow_type.trim().is_empty() {
                        let at = match el.start_arrow_type.trim() {
                            "stealth" | "diamond" | "oval" | "arrow" | "triangle" => {
                                el.start_arrow_type.trim()
                            }
                            _ => "triangle",
                        };
                        cxn_arr.push_str(&format!(r#"<a:headEnd type="{at}"/>"#));
                    }
                    if el.end_arrow || !el.end_arrow_type.trim().is_empty() {
                        let at = match el.end_arrow_type.trim() {
                            "stealth" | "diamond" | "oval" | "arrow" | "triangle" => {
                                el.end_arrow_type.trim()
                            }
                            _ => "triangle",
                        };
                        cxn_arr.push_str(&format!(r#"<a:tailEnd type="{at}"/>"#));
                    }
                    sxml.push_str(&format!(
                        r#"<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{sp_id}" name="{sp_name}"{descr_attr}{hidden_attr}/>{cnv_cxn_xml}<p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm{rot_attr}{flip_attr}><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="{cxn_prst}"><a:avLst/></a:prstGeom><a:ln w="{cxn_lw}"><a:solidFill><a:srgbClr val="{cxn_col}"/></a:solidFill>{cxn_dash}{cxn_arr}</a:ln></p:spPr></p:cxnSp>"#
                    ));
                    continue;
                }

                let prst = match el.kind.as_str() {
                    "textbox" | "rect" => "rect",
                    "roundRect" => "roundRect",
                    "ellipse" => "ellipse",
                    "triangle" => "triangle",
                    "diamond" => "diamond",
                    "rightArrow" => "rightArrow",
                    "star5" => "star5",
                    "line" => "line",
                    "wedgeRoundRectCallout" => "wedgeRoundRectCallout",
                    "wedgeRectCallout" => "wedgeRectCallout",
                    "wedgeEllipseCallout" => "wedgeEllipseCallout",
                    "cloudCallout" => "cloudCallout",
                    "actionButtonForwardNext" => "actionButtonForwardNext",
                    "actionButtonBackPrevious" => "actionButtonBackPrevious",
                    "actionButtonHome" => "actionButtonHome",
                    "actionButtonInformation" => "actionButtonInformation",
                    "actionButtonBeginning" => "actionButtonBeginning",
                    "actionButtonEnd" => "actionButtonEnd",
                    "actionButtonReturn" => "actionButtonReturn",
                    "actionButtonSound" => "actionButtonSound",
                    _ => "rect",
                };
                let tx_attr = if el.kind == "textbox" && el.placeholder.is_empty() {
                    r#" txBox="1""#
                } else {
                    ""
                };
                let sp_pat_prst = el.fill_pattern.trim();
                let fill_xml = if !el.fill_image_name.trim().is_empty() {
                    let frid = format!("rId{next_rid}");
                    next_rid += 1;
                    let fsafe = Path::new(el.fill_image_name.trim())
                        .file_name()
                        .and_then(|s| s.to_str())
                        .unwrap_or("fill.png");
                    srels.push_str(&format!(
                        r#"<Relationship Id="{frid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/{fsafe}"/>"#
                    ));
                    let alpha = match el.img_alpha_pct {
                        pct if pct > 0.0 && pct < 100.0 => {
                            format!(r#"<a:alphaModFix amt="{}"/>"#, (pct * 1000.0).round())
                        }
                        _ => String::new(),
                    };
                    if el.fill_image_tile {
                        format!(
                            r#"<a:blipFill rotWithShape="1"><a:blip r:embed="{frid}">{alpha}</a:blip><a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/></a:blipFill>"#
                        )
                    } else {
                        format!(
                            r#"<a:blipFill rotWithShape="1"><a:blip r:embed="{frid}">{alpha}</a:blip><a:stretch><a:fillRect/></a:stretch></a:blipFill>"#
                        )
                    }
                } else if !sp_pat_prst.is_empty() {
                    let pfg = el.fill_pattern_fg.trim().trim_start_matches('#');
                    let pbg = el.fill_pattern_bg.trim().trim_start_matches('#');
                    let fg_use = if pfg.is_empty() {
                        if !el.fill_color.trim().is_empty() {
                            el.fill_color.trim().trim_start_matches('#')
                        } else {
                            "185ABD"
                        }
                    } else {
                        pfg
                    };
                    let bg_use = if pbg.is_empty() { "FFFFFF" } else { pbg };
                    format!(
                        r#"<a:pattFill prst="{}"><a:fgClr><a:srgbClr val="{}"/></a:fgClr><a:bgClr><a:srgbClr val="{}"/></a:bgClr></a:pattFill>"#,
                        xml_escape(sp_pat_prst),
                        xml_escape(fg_use),
                        xml_escape(bg_use)
                    )
                } else if !el.fill_color.is_empty() {
                    let fhex = xml_escape(el.fill_color.trim_start_matches('#'));
                    let g_end = el.fill_gradient_end.trim().trim_start_matches('#');
                    if !g_end.is_empty() && !g_end.eq_ignore_ascii_case(&fhex) {
                        let g_mid = el.fill_gradient_mid_color.trim().trim_start_matches('#');
                        let mid_stop_xml =
                            if g_mid.len() == 6 && g_mid.chars().all(|c| c.is_ascii_hexdigit()) {
                                let mpos = if el.fill_gradient_mid_pos > 0.0 {
                                    (el.fill_gradient_mid_pos.clamp(0.05, 0.95) * 100000.0).round()
                                        as u32
                                } else {
                                    50000
                                };
                                format!(
                                    r#"<a:gs pos="{mpos}"><a:srgbClr val="{}"/></a:gs>"#,
                                    g_mid.to_ascii_uppercase()
                                )
                            } else {
                                String::new()
                            };
                        let gtype = el.fill_gradient_type.trim();
                        let geom_xml = if matches!(gtype, "circle" | "rect" | "shape") {
                            format!(
                                r#"<a:path path="{gtype}"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>"#
                            )
                        } else {
                            let ang_units = (el.fill_gradient_angle_deg.rem_euclid(360.0) * 60000.0)
                                .round() as u32;
                            format!(r#"<a:lin ang="{ang_units}" scaled="1"/>"#)
                        };
                        format!(
                            r#"<a:gradFill flip="none" rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="{fhex}"/></a:gs>{mid_stop_xml}<a:gs pos="100000"><a:srgbClr val="{}"/></a:gs></a:gsLst>{geom_xml}<a:tileRect/></a:gradFill>"#,
                            xml_escape(g_end)
                        )
                    } else {
                        let op = if el.fill_opacity <= 0.0 {
                            1.0
                        } else {
                            el.fill_opacity.clamp(0.05, 1.0)
                        };
                        if (op - 1.0).abs() > 0.005 {
                            let a_val = (op * 100000.0).round() as u32;
                            format!(
                                r#"<a:solidFill><a:srgbClr val="{fhex}"><a:alpha val="{a_val}"/></a:srgbClr></a:solidFill>"#
                            )
                        } else {
                            format!(r#"<a:solidFill><a:srgbClr val="{fhex}"/></a:solidFill>"#)
                        }
                    }
                } else {
                    "<a:noFill/>".to_string()
                };
                let has_start_arr = el.start_arrow || !el.start_arrow_type.trim().is_empty();
                let has_end_arr = el.end_arrow || !el.end_arrow_type.trim().is_empty();
                let mut arrow_xml = String::new();
                if has_start_arr {
                    let atype = match el.start_arrow_type.trim() {
                        "stealth" | "diamond" | "oval" | "arrow" | "triangle" => {
                            el.start_arrow_type.trim()
                        }
                        _ => "triangle",
                    };
                    let aw = match el.start_arrow_w.trim() {
                        "sm" => r#" w="sm""#,
                        "med" => r#" w="med""#,
                        "lg" => r#" w="lg""#,
                        _ => "",
                    };
                    let al = match el.start_arrow_len.trim() {
                        "sm" => r#" len="sm""#,
                        "med" => r#" len="med""#,
                        "lg" => r#" len="lg""#,
                        _ => "",
                    };
                    arrow_xml.push_str(&format!(r#"<a:headEnd type="{atype}"{aw}{al}/>"#));
                }
                if has_end_arr {
                    let atype = match el.end_arrow_type.trim() {
                        "stealth" | "diamond" | "oval" | "arrow" | "triangle" => {
                            el.end_arrow_type.trim()
                        }
                        _ => "triangle",
                    };
                    let aw = match el.end_arrow_w.trim() {
                        "sm" => r#" w="sm""#,
                        "med" => r#" w="med""#,
                        "lg" => r#" w="lg""#,
                        _ => "",
                    };
                    let al = match el.end_arrow_len.trim() {
                        "sm" => r#" len="sm""#,
                        "med" => r#" len="med""#,
                        "lg" => r#" len="lg""#,
                        _ => "",
                    };
                    arrow_xml.push_str(&format!(r#"<a:tailEnd type="{atype}"{aw}{al}/>"#));
                }
                let ln_xml = if !el.stroke_color.is_empty() || has_start_arr || has_end_arr {
                    let lw = (width_or(el.stroke_pt, 0.75) * EMU_PER_PT).round() as i64;
                    let dash_xml = if !el.stroke_custom_dash.is_empty() {
                        let mut ds = String::from("<a:custDash>");
                        for &(d_pct, sp_pct) in &el.stroke_custom_dash {
                            ds.push_str(&format!(
                                r#"<a:ds d="{}" sp="{}"/>"#,
                                d_pct.max(1) * 1000,
                                sp_pct.max(1) * 1000
                            ));
                        }
                        ds.push_str("</a:custDash>");
                        ds
                    } else {
                        match el.stroke_dash.trim() {
                            "dash" => r#"<a:prstDash val="dash"/>"#.to_string(),
                            "dot" => r#"<a:prstDash val="sysDot"/>"#.to_string(),
                            _ => String::new(),
                        }
                    };
                    let scol = if el.stroke_color.is_empty() {
                        "1F1F1F"
                    } else {
                        el.stroke_color.trim_start_matches('#')
                    };
                    let cap_attr = match el.stroke_cap.trim() {
                        "flat" => r#" cap="flat""#,
                        "rnd" => r#" cap="rnd""#,
                        "sq" => r#" cap="sq""#,
                        _ => "",
                    };
                    let cmpd_attr = match el.stroke_compound.trim() {
                        "sng" => r#" cmpd="sng""#,
                        "dbl" => r#" cmpd="dbl""#,
                        "thickThin" => r#" cmpd="thickThin""#,
                        "thinThick" => r#" cmpd="thinThick""#,
                        "tri" => r#" cmpd="tri""#,
                        _ => "",
                    };
                    let join_xml = match el.stroke_join.trim() {
                        "round" => "<a:round/>",
                        "bevel" => "<a:bevel/>",
                        "miter" => r#"<a:miter lim="800000"/>"#,
                        _ => "",
                    };
                    format!(
                        r#"<a:ln w="{lw}"{cap_attr}{cmpd_attr}><a:solidFill><a:srgbClr val="{}"/></a:solidFill>{dash_xml}{join_xml}{arrow_xml}</a:ln>"#,
                        xml_escape(scol)
                    )
                } else {
                    "<a:ln><a:noFill/></a:ln>".to_string()
                };
                let mut eff_children = String::new();
                if el.glow_radius_pt > 0.05 && !el.glow_color.trim().is_empty() {
                    let g_rad = (el.glow_radius_pt.clamp(0.5, 64.0) * EMU_PER_PT).round() as i64;
                    let g_hex = el.glow_color.trim().trim_start_matches('#');
                    eff_children.push_str(&format!(
                        r#"<a:glow rad="{g_rad}"><a:srgbClr val="{}"><a:alpha val="60000"/></a:srgbClr></a:glow>"#,
                        xml_escape(g_hex)
                    ));
                }
                if el.inner_shadow {
                    eff_children.push_str(
                        r#"<a:innerShdw blurRad="63500" dist="35921" dir="2700000"><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:innerShdw>"#,
                    );
                }
                if el.shadow {
                    eff_children.push_str(
                        r#"<a:outerShdw blurRad="63500" dist="37357" dir="2700000" rotWithShape="0"><a:scrgbClr r="0" g="0" b="0"><a:alpha val="38000"/></a:scrgbClr></a:outerShdw>"#,
                    );
                }
                if !el.preset_shadow.trim().is_empty() {
                    let ps_name = el.preset_shadow.trim();
                    let ps_col = {
                        let c = el.preset_shadow_color.trim().trim_start_matches('#');
                        if c.len() == 6 && c.chars().all(|ch| ch.is_ascii_hexdigit()) {
                            c.to_ascii_uppercase()
                        } else {
                            "000000".to_string()
                        }
                    };
                    eff_children.push_str(&format!(
                        r#"<a:prstShdw prst="{}" dist="38100" dir="2700000"><a:srgbClr val="{ps_col}"><a:alpha val="45000"/></a:srgbClr></a:prstShdw>"#,
                        xml_escape(ps_name)
                    ));
                }
                if el.reflection {
                    eff_children.push_str(
                        r#"<a:reflection blurRad="6350" stA="52000" endA="300" endPos="35000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>"#,
                    );
                }
                if el.soft_edge_pt > 0.05 {
                    let se_rad = (el.soft_edge_pt.clamp(0.5, 64.0) * EMU_PER_PT).round() as i64;
                    eff_children.push_str(&format!(r#"<a:softEdge rad="{se_rad}"/>"#));
                }
                let effect_xml = if eff_children.is_empty() {
                    String::new()
                } else {
                    format!("<a:effectLst>{eff_children}</a:effectLst>")
                };
                let has_bevel = !el.bevel_preset.trim().is_empty();
                let has_bevel_bottom = !el.bevel_bottom_preset.trim().is_empty();
                let has_extrusion = el.extrusion_pt > 0.05;
                let has_contour = el.contour_pt > 0.05;
                let has_cam_rot = el.camera_rot_lat_deg.abs() > 0.01
                    || el.camera_rot_lon_deg.abs() > 0.01
                    || el.camera_rot_rev_deg.abs() > 0.01;
                let has_scene_cfg = !el.camera_preset.trim().is_empty()
                    || has_cam_rot
                    || !el.light_rig.trim().is_empty()
                    || !el.light_dir.trim().is_empty();
                let mat_clean = match el.material_preset.trim() {
                    "plastic" | "metal" | "matte" | "warmMatte" | "dkEdge" | "softEdge"
                    | "flat" | "powder" | "translucentPowder" | "clear" | "legacyMetal"
                    | "legacyMatte" | "legacyPlastic" | "legacyWireframe" => {
                        el.material_preset.trim()
                    }
                    _ => "",
                };
                let sp3d_xml = if has_bevel
                    || has_bevel_bottom
                    || has_extrusion
                    || has_contour
                    || !el.extrusion_color.trim().is_empty()
                    || !el.contour_color.trim().is_empty()
                    || !mat_clean.is_empty()
                    || has_scene_cfg
                {
                    let cam_prst = if !el.camera_preset.trim().is_empty() {
                        xml_escape(el.camera_preset.trim())
                    } else {
                        "orthographicFront".to_string()
                    };
                    let cam_xml = if has_cam_rot {
                        let to_angle = |d: f64| -> i64 {
                            let norm = ((d % 360.0) + 360.0) % 360.0;
                            (norm * 60000.0).round() as i64
                        };
                        format!(
                            r#"<a:camera prst="{cam_prst}"><a:rot lat="{}" lon="{}" rev="{}"/></a:camera>"#,
                            to_angle(el.camera_rot_lat_deg),
                            to_angle(el.camera_rot_lon_deg),
                            to_angle(el.camera_rot_rev_deg)
                        )
                    } else {
                        format!(r#"<a:camera prst="{cam_prst}"/>"#)
                    };
                    let rig_val = if !el.light_rig.trim().is_empty() {
                        xml_escape(el.light_rig.trim())
                    } else {
                        "threePt".to_string()
                    };
                    let dir_val = match el.light_dir.trim() {
                        "tl" | "t" | "tr" | "l" | "r" | "bl" | "b" | "br" => el.light_dir.trim(),
                        _ => "t",
                    };
                    let scene_xml = format!(
                        r#"<a:scene3d>{cam_xml}<a:lightRig rig="{rig_val}" dir="{dir_val}"/></a:scene3d>"#
                    );
                    let mut sp3d_attrs = String::new();
                    if has_extrusion {
                        let eh = (el.extrusion_pt.clamp(0.5, 500.0) * EMU_PER_PT).round() as i64;
                        sp3d_attrs.push_str(&format!(r#" extrusionH="{eh}""#));
                    }
                    if has_contour {
                        let cw = (el.contour_pt.clamp(0.25, 48.0) * EMU_PER_PT).round() as i64;
                        sp3d_attrs.push_str(&format!(r#" contourW="{cw}""#));
                    }
                    if !mat_clean.is_empty() {
                        sp3d_attrs.push_str(&format!(r#" prstMaterial="{mat_clean}""#));
                    }
                    let mut bevel_children = String::new();
                    if has_bevel {
                        let bprst = match el.bevel_preset.trim() {
                            "relaxedInset" | "softRound" | "convex" | "slope" | "angle"
                            | "cross" | "coolSlant" | "divot" | "riblet" | "hardEdge"
                            | "artDeco" => el.bevel_preset.trim(),
                            _ => "circle",
                        };
                        let bw = ((if el.bevel_width_pt > 0.1 {
                            el.bevel_width_pt
                        } else {
                            6.0
                        })
                        .clamp(0.5, 48.0)
                            * EMU_PER_PT)
                            .round() as i64;
                        let bh = ((if el.bevel_height_pt > 0.1 {
                            el.bevel_height_pt
                        } else {
                            3.0
                        })
                        .clamp(0.5, 48.0)
                            * EMU_PER_PT)
                            .round() as i64;
                        bevel_children
                            .push_str(&format!(r#"<a:bevelT w="{bw}" h="{bh}" prst="{bprst}"/>"#));
                    }
                    if has_bevel_bottom {
                        let bprst = match el.bevel_bottom_preset.trim() {
                            "relaxedInset" | "softRound" | "convex" | "slope" | "angle"
                            | "cross" | "coolSlant" | "divot" | "riblet" | "hardEdge"
                            | "artDeco" => el.bevel_bottom_preset.trim(),
                            _ => "circle",
                        };
                        let bw = ((if el.bevel_bottom_width_pt > 0.1 {
                            el.bevel_bottom_width_pt
                        } else {
                            6.0
                        })
                        .clamp(0.5, 48.0)
                            * EMU_PER_PT)
                            .round() as i64;
                        let bh = ((if el.bevel_bottom_height_pt > 0.1 {
                            el.bevel_bottom_height_pt
                        } else {
                            3.0
                        })
                        .clamp(0.5, 48.0)
                            * EMU_PER_PT)
                            .round() as i64;
                        bevel_children
                            .push_str(&format!(r#"<a:bevelB w="{bw}" h="{bh}" prst="{bprst}"/>"#));
                    }
                    let ext_clr = el.extrusion_color.trim().trim_start_matches('#');
                    if ext_clr.len() == 6 && ext_clr.chars().all(|c| c.is_ascii_hexdigit()) {
                        bevel_children.push_str(&format!(
                            r#"<a:extrusionClr><a:srgbClr val="{}"/></a:extrusionClr>"#,
                            ext_clr.to_ascii_uppercase()
                        ));
                    }
                    let cnt_clr = el.contour_color.trim().trim_start_matches('#');
                    if cnt_clr.len() == 6 && cnt_clr.chars().all(|c| c.is_ascii_hexdigit()) {
                        bevel_children.push_str(&format!(
                            r#"<a:contourClr><a:srgbClr val="{}"/></a:contourClr>"#,
                            cnt_clr.to_ascii_uppercase()
                        ));
                    }
                    if bevel_children.is_empty() && sp3d_attrs.is_empty() {
                        scene_xml
                    } else if bevel_children.is_empty() {
                        format!("{scene_xml}<a:sp3d{sp3d_attrs}/>")
                    } else {
                        format!("{scene_xml}<a:sp3d{sp3d_attrs}>{bevel_children}</a:sp3d>")
                    }
                } else {
                    String::new()
                };
                let algn = match el.align.as_str() {
                    "center" => "ctr",
                    "right" => "r",
                    _ => "l",
                };
                let sz = (el.font_size_pt * 100.0).round() as i64;
                let b_attr = if el.bold { r#" b="1""# } else { "" };
                let i_attr = if el.italic { r#" i="1""# } else { "" };
                let u_style = el.underline_style.trim();
                let u_attr_owned = if !u_style.is_empty()
                    && matches!(
                        u_style,
                        "sng"
                            | "dbl"
                            | "heavy"
                            | "dotted"
                            | "dottedHeavy"
                            | "dash"
                            | "dashHeavy"
                            | "wavy"
                            | "wavyHeavy"
                            | "wavyDbl"
                    ) {
                    format!(r#" u="{u_style}""#)
                } else if el.underline {
                    r#" u="sng""#.to_string()
                } else {
                    String::new()
                };
                let u_attr = u_attr_owned.as_str();
                let st_attr = if el.double_strike {
                    r#" strike="dblStrike""#
                } else if el.strike {
                    r#" strike="sngStrike""#
                } else {
                    ""
                };
                let cap_attr = if el.all_caps {
                    r#" cap="all""#
                } else if el.small_caps {
                    r#" cap="small""#
                } else {
                    ""
                };
                let baseline_attr = if el.text_baseline_pct != 0 {
                    let bl = el.text_baseline_pct.clamp(-100, 100) * 1000;
                    format!(r#" baseline="{bl}""#)
                } else {
                    String::new()
                };
                let hl_clean = el.text_highlight.trim().trim_start_matches('#');
                let rpr_highlight_xml =
                    if hl_clean.len() == 6 && hl_clean.chars().all(|c| c.is_ascii_hexdigit()) {
                        format!(
                            r#"<a:highlight><a:srgbClr val="{}"/></a:highlight>"#,
                            hl_clean.to_ascii_uppercase()
                        )
                    } else {
                        String::new()
                    };
                let spc_attr = if el.char_spacing_pt.abs() > 0.01 {
                    let spc_hundredths =
                        (el.char_spacing_pt.clamp(-20.0, 100.0) * 100.0).round() as i32;
                    format!(r#" spc="{spc_hundredths}""#)
                } else {
                    String::new()
                };
                let kern_attr = if el.kern_pt > 0.05 {
                    let kh = (el.kern_pt.clamp(1.0, 4000.0) * 100.0).round() as u32;
                    format!(r#" kern="{kh}""#)
                } else {
                    String::new()
                };
                let tc = el.text_color.trim_start_matches('#');

                let ln_spc_xml = if (el.line_spacing - 1.0).abs() > 0.02 && el.line_spacing >= 0.5 {
                    let pct = (el.line_spacing.clamp(0.5, 4.0) * 100000.0).round() as u32;
                    format!(r#"<a:lnSpc><a:spcPct val="{pct}"/></a:lnSpc>"#)
                } else {
                    String::new()
                };
                let spc_bef_xml = if el.space_before_pt > 0.05 {
                    let pts = (el.space_before_pt.clamp(0.0, 72.0) * 100.0).round() as u32;
                    format!(r#"<a:spcBef><a:spcPts val="{pts}"/></a:spcBef>"#)
                } else {
                    String::new()
                };
                let spc_aft_xml = if el.space_after_pt > 0.05 {
                    let pts = (el.space_after_pt.clamp(0.0, 72.0) * 100.0).round() as u32;
                    format!(r#"<a:spcAft><a:spcPts val="{pts}"/></a:spcAft>"#)
                } else {
                    String::new()
                };
                let spc_children = format!("{ln_spc_xml}{spc_bef_xml}{spc_aft_xml}");
                let bu_clr_clean = el.bullet_color.trim().trim_start_matches('#');
                let bu_clr_xml = if bu_clr_clean.len() == 6
                    && bu_clr_clean.chars().all(|c| c.is_ascii_hexdigit())
                {
                    format!(
                        r#"<a:buClr><a:srgbClr val="{}"/></a:buClr>"#,
                        bu_clr_clean.to_ascii_uppercase()
                    )
                } else {
                    String::new()
                };
                let bu_sz_xml = if el.bullet_size_pt > 0.05 {
                    let bpts = (el.bullet_size_pt.clamp(1.0, 4000.0) * 100.0).round() as u32;
                    format!(r#"<a:buSzPts val="{bpts}"/>"#)
                } else if el.bullet_size_pct > 0 {
                    let bsp = el.bullet_size_pct.clamp(25, 400) * 1000;
                    format!(r#"<a:buSzPct val="{bsp}"/>"#)
                } else {
                    String::new()
                };
                let bu_style_xml = format!("{bu_clr_xml}{bu_sz_xml}");
                let rtl_attr = if el.rtl { r#" rtl="1""# } else { "" };
                let lvl_attr = if el.para_indent_level > 0 {
                    format!(r#" lvl="{}""#, el.para_indent_level.min(8))
                } else {
                    String::new()
                };
                let tab_lst_xml = if !el.tab_stops.is_empty() {
                    let mut tabs = String::new();
                    for ts in &el.tab_stops {
                        if ts.pos_pt > 0.0 {
                            let pos_emu = (ts.pos_pt * EMU_PER_PT).round() as i64;
                            let algn_t = match ts.align.trim() {
                                "ctr" | "center" => "ctr",
                                "r" | "right" => "r",
                                "dec" | "decimal" => "dec",
                                _ => "l",
                            };
                            tabs.push_str(&format!(r#"<a:tab pos="{pos_emu}" algn="{algn_t}"/>"#));
                        }
                    }
                    if tabs.is_empty() {
                        String::new()
                    } else {
                        format!("<a:tabLst>{tabs}</a:tabLst>")
                    }
                } else {
                    String::new()
                };
                let def_tab_attr = if el.para_def_tab_sz_pt > 0.05 {
                    let dt_emu =
                        (el.para_def_tab_sz_pt.clamp(1.0, 720.0) * EMU_PER_PT).round() as i64;
                    format!(r#" defTabSz="{dt_emu}""#)
                } else {
                    String::new()
                };
                let list_mar_l_emu = if el.para_left_indent_pt > 0.05 {
                    (el.para_left_indent_pt.clamp(0.0, 500.0) * EMU_PER_PT).round() as i64
                } else {
                    228600
                };
                let list_ind_emu = if el.para_first_line_indent_pt.abs() > 0.05 {
                    (el.para_first_line_indent_pt.clamp(-500.0, 500.0) * EMU_PER_PT).round() as i64
                } else {
                    -228600
                };
                let plain_mar_l_attr = if el.para_left_indent_pt > 0.05 {
                    let ml_emu =
                        (el.para_left_indent_pt.clamp(0.0, 500.0) * EMU_PER_PT).round() as i64;
                    format!(r#" marL="{ml_emu}""#)
                } else {
                    String::new()
                };
                let plain_ind_attr = if el.para_first_line_indent_pt.abs() > 0.05 {
                    let ind_emu = (el.para_first_line_indent_pt.clamp(-500.0, 500.0) * EMU_PER_PT)
                        .round() as i64;
                    format!(r#" indent="{ind_emu}""#)
                } else {
                    String::new()
                };
                let mar_r_attr = if el.para_right_indent_pt > 0.05 {
                    let mr_emu =
                        (el.para_right_indent_pt.clamp(0.0, 500.0) * EMU_PER_PT).round() as i64;
                    format!(r#" marR="{mr_emu}""#)
                } else {
                    String::new()
                };
                let num_type_val = match el.bullet_num_type.trim() {
                    "arabicParenR" | "arabicParenBoth" | "romanUcPeriod" | "romanLcPeriod"
                    | "romanUcParenR" | "romanLcParenR" | "alphaUcPeriod" | "alphaLcPeriod"
                    | "alphaUcParenR" | "alphaLcParenR" => el.bullet_num_type.trim(),
                    _ => "arabicPeriod",
                };
                let start_at_attr = if el.bullet_start_at >= 2 {
                    format!(r#" startAt="{}""#, el.bullet_start_at.min(32767))
                } else {
                    String::new()
                };
                let custom_bchar = el.bullet_char.trim();
                // Some designs indent text with a bullet that is only a space
                let bchar_val = if !el.bullet_char.is_empty() {
                    el.bullet_char.as_str()
                } else {
                    "•"
                };
                let bchar_esc = xml_escape(bchar_val);
                let bfont_val = if !el.bullet_font.trim().is_empty() {
                    el.bullet_font.trim()
                } else {
                    "Arial"
                };
                let bfont_esc = xml_escape(bfont_val);
                let text_solid_fill_xml = {
                    let t_op = el.text_opacity.clamp(0.05, 1.0);
                    let tc_esc = xml_escape(tc);
                    if (t_op - 1.0).abs() > 0.005 {
                        let a_val = (t_op * 100000.0).round() as u32;
                        format!(
                            r#"<a:solidFill><a:srgbClr val="{tc_esc}"><a:alpha val="{a_val}"/></a:srgbClr></a:solidFill>"#
                        )
                    } else {
                        format!(r#"<a:solidFill><a:srgbClr val="{tc_esc}"/></a:solidFill>"#)
                    }
                };
                let rpr_ln_xml = {
                    let oc = el.text_outline_color.trim().trim_start_matches('#');
                    if oc.len() == 6 && oc.chars().all(|c| c.is_ascii_hexdigit()) {
                        let ow_pt = if el.text_outline_pt > 0.05 {
                            el.text_outline_pt
                        } else {
                            1.0
                        };
                        let ow_emu = (ow_pt.clamp(0.25, 24.0) * EMU_PER_PT).round() as i64;
                        format!(
                            r#"<a:ln w="{ow_emu}"><a:solidFill><a:srgbClr val="{}"/></a:solidFill></a:ln>"#,
                            oc.to_ascii_uppercase()
                        )
                    } else {
                        String::new()
                    }
                };
                let rpr_effect_xml = {
                    let mut inner = String::new();
                    let tgc = el.text_glow_color.trim().trim_start_matches('#');
                    if el.text_glow_radius_pt > 0.05
                        && tgc.len() == 6
                        && tgc.chars().all(|c| c.is_ascii_hexdigit())
                    {
                        let tg_rad =
                            (el.text_glow_radius_pt.clamp(0.5, 64.0) * EMU_PER_PT).round() as i64;
                        inner.push_str(&format!(
                            r#"<a:glow rad="{tg_rad}"><a:srgbClr val="{}"><a:alpha val="60000"/></a:srgbClr></a:glow>"#,
                            tgc.to_ascii_uppercase()
                        ));
                    }
                    if el.text_shadow {
                        inner.push_str(
                            r#"<a:outerShdw blurRad="63500" dist="37357" dir="2700000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="45000"/></a:srgbClr></a:outerShdw>"#,
                        );
                    }
                    if inner.is_empty() {
                        String::new()
                    } else {
                        format!("<a:effectLst>{inner}</a:effectLst>")
                    }
                };
                let bullet_blip_rid = if !el.bullet_image_name.trim().is_empty() {
                    let brid = format!("rId{next_rid}");
                    next_rid += 1;
                    let bsafe = Path::new(el.bullet_image_name.trim())
                        .file_name()
                        .and_then(|s| s.to_str())
                        .unwrap_or("bullet.png");
                    srels.push_str(&format!(
                        r#"<Relationship Id="{brid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/{bsafe}"/>"#
                    ));
                    Some(brid)
                } else {
                    None
                };
                let mut paras_xml = String::new();
                for line in el.text.split('\n') {
                    let (ppr_xml, clean_line) = if let Some(ref brid) = bullet_blip_rid {
                        if !line.trim().is_empty() {
                            (
                                format!(
                                    r#"<a:pPr algn="{algn}"{lvl_attr}{rtl_attr} marL="{list_mar_l_emu}"{mar_r_attr} indent="{list_ind_emu}"{def_tab_attr}>{spc_children}<a:buBlip><a:blip r:embed="{brid}"/></a:buBlip>{tab_lst_xml}</a:pPr>"#
                                ),
                                line.strip_prefix("• ").unwrap_or(line),
                            )
                        } else {
                            (
                                format!(
                                    r#"<a:pPr algn="{algn}"{lvl_attr}{rtl_attr}{plain_mar_l_attr}{mar_r_attr}{plain_ind_attr}{def_tab_attr}/>"#
                                ),
                                line,
                            )
                        }
                    } else if el.list_kind == "numbered" && !line.trim().is_empty() {
                        (
                            format!(
                                r#"<a:pPr algn="{algn}"{lvl_attr}{rtl_attr} marL="{list_mar_l_emu}"{mar_r_attr} indent="{list_ind_emu}"{def_tab_attr}>{spc_children}{bu_style_xml}<a:buAutoNum type="{num_type_val}"{start_at_attr}/>{tab_lst_xml}</a:pPr>"#
                            ),
                            line.strip_prefix("• ").unwrap_or(line),
                        )
                    } else if let Some(rest) = line.strip_prefix("• ") {
                        (
                            format!(
                                r#"<a:pPr algn="{algn}"{lvl_attr}{rtl_attr} marL="{list_mar_l_emu}"{mar_r_attr} indent="{list_ind_emu}"{def_tab_attr}>{spc_children}{bu_style_xml}<a:buFont typeface="{bfont_esc}"/><a:buChar char="{bchar_esc}"/>{tab_lst_xml}</a:pPr>"#
                            ),
                            rest,
                        )
                    } else if (el.list_kind == "bullet" || !custom_bchar.is_empty())
                        && !line.trim().is_empty()
                    {
                        (
                            format!(
                                r#"<a:pPr algn="{algn}"{lvl_attr}{rtl_attr} marL="{list_mar_l_emu}"{mar_r_attr} indent="{list_ind_emu}"{def_tab_attr}>{spc_children}{bu_style_xml}<a:buFont typeface="{bfont_esc}"/><a:buChar char="{bchar_esc}"/>{tab_lst_xml}</a:pPr>"#
                            ),
                            line,
                        )
                    } else if !spc_children.is_empty() || !tab_lst_xml.is_empty() {
                        (
                            format!(
                                r#"<a:pPr algn="{algn}"{lvl_attr}{rtl_attr}{plain_mar_l_attr}{mar_r_attr}{plain_ind_attr}{def_tab_attr}>{spc_children}{tab_lst_xml}</a:pPr>"#
                            ),
                            line,
                        )
                    } else {
                        (
                            format!(
                                r#"<a:pPr algn="{algn}"{lvl_attr}{rtl_attr}{plain_mar_l_attr}{mar_r_attr}{plain_ind_attr}{def_tab_attr}/>"#
                            ),
                            line,
                        )
                    };
                    let rpr_hover_xml = if !el.text_hover_url.trim().is_empty() {
                        let mrid = format!("rId{next_rid}");
                        next_rid += 1;
                        srels.push_str(&format!(
                            r#"<Relationship Id="{mrid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{}" TargetMode="External"/>"#,
                            xml_escape(el.text_hover_url.trim())
                        ));
                        format!(r#"<a:hlinkMouseOver r:id="{mrid}"/>"#)
                    } else {
                        String::new()
                    };
                    paras_xml.push_str(&format!(
                        r#"<a:p>{ppr_xml}<a:r><a:rPr lang="vi-VN" sz="{sz}"{b_attr}{i_attr}{u_attr}{st_attr}{kern_attr}{cap_attr}{spc_attr}{baseline_attr}>{rpr_ln_xml}{text_solid_fill_xml}{rpr_effect_xml}{rpr_highlight_xml}<a:latin typeface="{}"/>{rpr_hover_xml}</a:rPr><a:t>{}</a:t></a:r></a:p>"#,
                        xml_escape(&el.font_family),
                        xml_escape(clean_line)
                    ));
                }
                if paras_xml.is_empty() {
                    paras_xml = "<a:p><a:endParaRPr lang=\"vi-VN\"/></a:p>".into();
                }

                let sp_cnv = if hlink_child.is_empty() {
                    format!(r#"<p:cNvPr id="{sp_id}" name="{sp_name}"{descr_attr}{hidden_attr}/>"#)
                } else {
                    format!(
                        r#"<p:cNvPr id="{sp_id}" name="{sp_name}"{descr_attr}{hidden_attr}>{hlink_child}</p:cNvPr>"#
                    )
                };
                let cnv_sp_pr = if el.lock_aspect_ratio {
                    format!(r#"<p:cNvSpPr{tx_attr}><a:spLocks noChangeAspect="1"/></p:cNvSpPr>"#)
                } else {
                    format!(r#"<p:cNvSpPr{tx_attr}/>"#)
                };
                let anchor_attr = match el.vertical_align.trim() {
                    "middle" => r#" anchor="ctr""#,
                    "bottom" => r#" anchor="b""#,
                    "top" => r#" anchor="t""#,
                    _ => "",
                };
                let col_attr = if el.text_columns > 1 {
                    format!(
                        r#" numCol="{}" spcCol="228600""#,
                        el.text_columns.clamp(1, 3)
                    )
                } else {
                    String::new()
                };
                let mut ins_attr = String::new();
                if el.margin_left_pt > 0.05 {
                    ins_attr.push_str(&format!(
                        r#" lIns="{}""#,
                        (el.margin_left_pt * EMU_PER_PT).round() as i64
                    ));
                }
                if el.margin_top_pt > 0.05 {
                    ins_attr.push_str(&format!(
                        r#" tIns="{}""#,
                        (el.margin_top_pt * EMU_PER_PT).round() as i64
                    ));
                }
                if el.margin_right_pt > 0.05 {
                    ins_attr.push_str(&format!(
                        r#" rIns="{}""#,
                        (el.margin_right_pt * EMU_PER_PT).round() as i64
                    ));
                }
                if el.margin_bottom_pt > 0.05 {
                    ins_attr.push_str(&format!(
                        r#" bIns="{}""#,
                        (el.margin_bottom_pt * EMU_PER_PT).round() as i64
                    ));
                }
                let av_lst_xml = if prst == "roundRect" && el.corner_radius_pct > 0.05 {
                    let adj_val = (el.corner_radius_pct.clamp(0.0, 50.0) * 1000.0).round() as u32;
                    format!(r#"<a:avLst><a:gd name="adj" fmla="val {adj_val}"/></a:avLst>"#)
                } else {
                    "<a:avLst/>".to_string()
                };
                let vert_attr = match el.text_vertical.trim() {
                    "vert" => r#" vert="vert""#,
                    "vert270" => r#" vert="vert270""#,
                    "eaVert" => r#" vert="eaVert""#,
                    _ => "",
                };
                let has_norm_scale =
                    el.autofit_font_scale_pct > 0.05 || el.autofit_ln_spc_reduction_pct > 0.05;
                let autofit_xml = if el.text_autofit.trim() == "shrink" || has_norm_scale {
                    let mut attrs = String::new();
                    if el.autofit_font_scale_pct > 0.05 {
                        let fs =
                            (el.autofit_font_scale_pct.clamp(1.0, 100.0) * 1000.0).round() as u32;
                        attrs.push_str(&format!(r#" fontScale="{fs}""#));
                    }
                    if el.autofit_ln_spc_reduction_pct > 0.05 {
                        let lr = (el.autofit_ln_spc_reduction_pct.clamp(0.0, 100.0) * 1000.0)
                            .round() as u32;
                        attrs.push_str(&format!(r#" lnSpcReduction="{lr}""#));
                    }
                    format!("<a:normAutofit{attrs}/>")
                } else {
                    match el.text_autofit.trim() {
                        "none" => "<a:noAutofit/>".to_string(),
                        "resize" => "<a:spAutoFit/>".to_string(),
                        _ => String::new(),
                    }
                };
                let warp_clean = el.text_warp.trim();
                let warp_xml = if !warp_clean.is_empty() && warp_clean != "textNoShape" {
                    format!(
                        r#"<a:prstTxWarp prst="{}"><a:avLst/></a:prstTxWarp>"#,
                        xml_escape(warp_clean)
                    )
                } else {
                    String::new()
                };
                let body_pr_children = format!("{warp_xml}{autofit_xml}");
                let wrap_val = if el.text_no_wrap { "none" } else { "square" };
                let upright_attr = if el.text_upright {
                    r#" upright="1""#
                } else {
                    ""
                };
                let anchor_ctr_attr = if el.text_anchor_ctr {
                    r#" anchorCtr="1""#
                } else {
                    ""
                };
                let body_rot_attr = if el.text_body_rot_deg.abs() > 0.01 {
                    let units = (el.text_body_rot_deg * 60000.0).round() as i64;
                    format!(r#" rot="{units}""#)
                } else {
                    String::new()
                };
                let compat_ln_attr = if el.text_compat_ln_spc {
                    r#" compatLnSpc="1""#
                } else {
                    ""
                };
                let force_aa_attr = if el.text_force_aa {
                    r#" forceAA="1""#
                } else {
                    ""
                };
                let from_wa_attr = if el.text_from_wordart {
                    r#" fromWordArt="1""#
                } else {
                    ""
                };
                let body_pr_xml = if body_pr_children.is_empty() {
                    format!(
                        r#"<a:bodyPr{body_rot_attr} wrap="{wrap_val}"{vert_attr}{ins_attr}{col_attr}{anchor_attr}{anchor_ctr_attr}{compat_ln_attr}{force_aa_attr}{from_wa_attr}{upright_attr}/>"#
                    )
                } else {
                    format!(
                        r#"<a:bodyPr{body_rot_attr} wrap="{wrap_val}"{vert_attr}{ins_attr}{col_attr}{anchor_attr}{anchor_ctr_attr}{compat_ln_attr}{force_aa_attr}{from_wa_attr}{upright_attr}>{body_pr_children}</a:bodyPr>"#
                    )
                };
                let geom_xml = if !el.custom_path.is_empty() {
                    let pw = w.max(1);
                    let ph = h.max(1);
                    let mut path_body = String::new();
                    for cmd in &el.custom_path {
                        match cmd.op.trim().to_ascii_uppercase().as_str() {
                            "M" if !cmd.pts.is_empty() => {
                                let px = (cmd.pts[0][0] * pw as f64).round() as i64;
                                let py = (cmd.pts[0][1] * ph as f64).round() as i64;
                                path_body.push_str(&format!(
                                    r#"<a:moveTo><a:pt x="{px}" y="{py}"/></a:moveTo>"#
                                ));
                            }
                            "L" if !cmd.pts.is_empty() => {
                                let px = (cmd.pts[0][0] * pw as f64).round() as i64;
                                let py = (cmd.pts[0][1] * ph as f64).round() as i64;
                                path_body.push_str(&format!(
                                    r#"<a:lnTo><a:pt x="{px}" y="{py}"/></a:lnTo>"#
                                ));
                            }
                            "C" if cmd.pts.len() >= 3 => {
                                path_body.push_str("<a:cubicBezTo>");
                                for pt in cmd.pts.iter().take(3) {
                                    let px = (pt[0] * pw as f64).round() as i64;
                                    let py = (pt[1] * ph as f64).round() as i64;
                                    path_body.push_str(&format!(r#"<a:pt x="{px}" y="{py}"/>"#));
                                }
                                path_body.push_str("</a:cubicBezTo>");
                            }
                            "Q" if cmd.pts.len() >= 2 => {
                                path_body.push_str("<a:quadBezTo>");
                                for pt in cmd.pts.iter().take(2) {
                                    let px = (pt[0] * pw as f64).round() as i64;
                                    let py = (pt[1] * ph as f64).round() as i64;
                                    path_body.push_str(&format!(r#"<a:pt x="{px}" y="{py}"/>"#));
                                }
                                path_body.push_str("</a:quadBezTo>");
                            }
                            "A" if cmd.pts.len() >= 2 => {
                                let wr = (cmd.pts[0][0].abs() * pw as f64).round().max(1.0) as i64;
                                let hr = (cmd.pts[0][1].abs() * ph as f64).round().max(1.0) as i64;
                                let st_ang = (cmd.pts[1][0] * 60000.0).round() as i64;
                                let sw_ang = (cmd.pts[1][1] * 60000.0).round() as i64;
                                path_body.push_str(&format!(
                                    r#"<a:arcTo wR="{wr}" hR="{hr}" stAng="{st_ang}" swAng="{sw_ang}"/>"#
                                ));
                            }
                            "Z" => path_body.push_str("<a:close/>"),
                            _ => {}
                        }
                    }
                    format!(
                        r#"<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="0" b="0"/><a:pathLst><a:path w="{pw}" h="{ph}">{path_body}</a:path></a:pathLst></a:custGeom>"#
                    )
                } else {
                    format!(r#"<a:prstGeom prst="{prst}">{av_lst_xml}</a:prstGeom>"#)
                };
                let nv_pr = match el.placeholder.as_str() {
                    ph @ ("title" | "ctrTitle" | "subTitle" | "body" | "obj" | "pic" | "chart"
                    | "tbl" | "clipArt" | "dgm" | "media") => {
                        let idx = match el.placeholder_idx {
                            0 => String::new(),
                            i => format!(r#" idx="{i}""#),
                        };
                        let ph_type = match ph {
                            "obj" => String::new(),
                            t => format!(r#" type="{t}""#),
                        };
                        format!("<p:nvPr><p:ph{ph_type}{idx}/></p:nvPr>")
                    }
                    _ => "<p:nvPr/>".to_string(),
                };
                if let Some(geom) = geom {
                    let geom = geom.to_xml();
                    sxml.push_str(&format!(
                        r#"<p:cxnSp><p:nvCxnSpPr>{sp_cnv}{cnv_cxn_xml}<p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm{rot_attr}{flip_attr}><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>{geom}{ln_xml}{effect_xml}</p:spPr></p:cxnSp>"#
                    ));
                    continue;
                }
                let kept_text = el.kept_text().and_then(|edited| {
                    ppt_inherit::restore_text(&el.source_text, edited, &mut |url| {
                        let rid = format!("rId{next_rid}");
                        next_rid += 1;
                        srels.push_str(&format!(
                            r#"<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{}" TargetMode="External"/>"#,
                            xml_escape(url)
                        ));
                        rid
                    })
                });
                let tx_body = kept_text.unwrap_or_else(|| {
                    format!("<p:txBody>{body_pr_xml}<a:lstStyle/>{paras_xml}</p:txBody>")
                });
                sxml.push_str(&format!(
                    r#"<p:sp><p:nvSpPr>{sp_cnv}{cnv_sp_pr}{nv_pr}</p:nvSpPr><p:spPr><a:xfrm{rot_attr}{flip_attr}><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>{geom_xml}{fill_xml}{ln_xml}{effect_xml}{sp3d_xml}</p:spPr>{tx_body}</p:sp>"#
                ));
            }

            let mut new_ids = ppt_keep::first_ids(
                slide
                    .elements
                    .iter()
                    .enumerate()
                    .map(|(i, el)| (el.source_id.as_str(), i + 2)),
            );
            // Shapes that still look like in the file get their own XML back
            let layout_path = format!("ppt/{layout}");
            for (i, el) in slide.elements.iter().enumerate().rev() {
                if el.source_shape.is_empty() || el.source_shape_key != el.shape_key(&layout_path) {
                    continue;
                }
                let to = starts.get(i + 1).copied().unwrap_or(sxml.len());
                let part = &sxml[starts[i]..to];
                let (Some(from), Some(end)) = (part.find("<p:spPr>"), part.find("</p:spPr>"))
                else {
                    continue;
                };
                let range = starts[i] + from..starts[i] + end + "</p:spPr>".len();
                let before = range.len();
                sxml.replace_range(range, &el.source_shape);
                for start in &mut starts[i + 1..] {
                    *start = *start + el.source_shape.len() - before;
                }
            }
            if slide.elements.iter().any(|el| !el.groups.is_empty()) {
                let ends = starts.iter().skip(1).copied().chain([sxml.len()]);
                let written: Vec<_> = slide
                    .elements
                    .iter()
                    .zip(starts.iter().copied().zip(ends))
                    .map(|(el, (from, to))| {
                        let [x, y, w, h] = [el.x_pt, el.y_pt, el.w_pt, el.h_pt]
                            .map(|v| (v * EMU_PER_PT).round() as i64);
                        ppt_keep::Written {
                            xml: from..to,
                            groups: &el.groups,
                            bounds: ppt_keep::bounds(x, y, w, h, el.rotation_deg),
                        }
                    })
                    .collect();
                // The header, footer and slide number come after the elements
                let mut next_id = slide.elements.len() + 6;
                let tree = ppt_keep::write_groups(&sxml, &written, 0, &mut next_id, &mut new_ids);
                sxml.truncate(tree_start);
                sxml.push_str(&tree);
            }

            let mut hf_sp_id = slide.elements.len() + 2;
            let sw_emu = (deck.slide_width_pt * EMU_PER_PT).round() as i64;
            let sh_emu = (deck.slide_height_pt * EMU_PER_PT).round() as i64;
            let hf_y = (sh_emu - (36.0 * EMU_PER_PT).round() as i64).max(0);
            let hf_h = (24.0 * EMU_PER_PT).round() as i64;
            if !slide.date_text.trim().is_empty() {
                let dx = (36.0 * EMU_PER_PT).round() as i64;
                let dw = (140.0 * EMU_PER_PT).round() as i64;
                sxml.push_str(&format!(
                    r#"<p:sp><p:nvSpPr><p:cNvPr id="{hf_sp_id}" name="Date Placeholder {hf_sp_id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="dt" sz="half" idx="10"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="{dx}" y="{hf_y}"/><a:ext cx="{dw}" cy="{hf_h}"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="l"/><a:r><a:rPr lang="vi-VN" sz="1200"><a:solidFill><a:srgbClr val="605E5C"/></a:solidFill></a:rPr><a:t>{}</a:t></a:r></a:p></p:txBody></p:sp>"#,
                    xml_escape(slide.date_text.trim())
                ));
                hf_sp_id += 1;
            }
            if !slide.footer_text.trim().is_empty() {
                let fx = sw_emu / 4;
                let fw = sw_emu / 2;
                sxml.push_str(&format!(
                    r#"<p:sp><p:nvSpPr><p:cNvPr id="{hf_sp_id}" name="Footer Placeholder {hf_sp_id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ftr" sz="quarter" idx="11"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="{fx}" y="{hf_y}"/><a:ext cx="{fw}" cy="{hf_h}"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="vi-VN" sz="1200"><a:solidFill><a:srgbClr val="605E5C"/></a:solidFill></a:rPr><a:t>{}</a:t></a:r></a:p></p:txBody></p:sp>"#,
                    xml_escape(slide.footer_text.trim())
                ));
                hf_sp_id += 1;
            }
            if slide.show_slide_number {
                let nx = (sw_emu - (96.0 * EMU_PER_PT).round() as i64).max(0);
                let nw = (72.0 * EMU_PER_PT).round() as i64;
                sxml.push_str(&format!(
                    r#"<p:sp><p:nvSpPr><p:cNvPr id="{hf_sp_id}" name="Slide Number Placeholder {hf_sp_id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" sz="quarter" idx="12"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="{nx}" y="{hf_y}"/><a:ext cx="{nw}" cy="{hf_h}"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="r"/><a:fld id="{{6C61E65A-29A8-4D47-BDB8-8B785ECA4C2C}}" type="slidenum"><a:rPr lang="vi-VN" sz="1200" smtClean="0"><a:solidFill><a:srgbClr val="605E5C"/></a:solidFill></a:rPr><a:t>{snum}</a:t></a:fld><a:endParaRPr lang="vi-VN"/></a:p></p:txBody></p:sp>"#
                ));
            }

            let slide_cust_data_xml = if slide.tags.iter().any(|(k, _)| !k.trim().is_empty()) {
                tag_part_seq += 1;
                let tag_rid = format!("rId{next_rid}");
                next_rid += 1;
                srels.push_str(&format!(
                    r#"<Relationship Id="{tag_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tags" Target="../tags/tag{tag_part_seq}.xml"/>"#
                ));
                let txml = build_tags_xml(&slide.tags);
                zip.start_file(format!("ppt/tags/tag{tag_part_seq}.xml"), opts)
                    .map_err(|e| e.to_string())?;
                zip.write_all(txml.as_bytes()).map_err(|e| e.to_string())?;
                format!(r#"<p:custDataLst><p:tags r:id="{tag_rid}"/></p:custDataLst>"#)
            } else {
                String::new()
            };
            sxml.push_str(&format!(
                "</p:spTree>{slide_cust_data_xml}</p:cSld>{}",
                slide.source_color_map
            ));
            let tdir_clean = match slide.transition_dir.trim() {
                "l" | "r" | "u" | "d" | "in" | "out" => slide.transition_dir.trim(),
                _ => "",
            };
            let is_morph_transition = slide.transition == "morph";
            let is_p14_transition = matches!(
                slide.transition.as_str(),
                "vortex" | "cube" | "doors" | "ripple" | "honeycomb" | "glitter" | "gallery"
            );
            let trans_tag_owned: String = match slide.transition.as_str() {
                "fade" => "<p:fade/>".to_string(),
                "push" => {
                    if matches!(tdir_clean, "l" | "r" | "u" | "d") {
                        format!(r#"<p:push dir="{tdir_clean}"/>"#)
                    } else {
                        "<p:push/>".to_string()
                    }
                }
                "wipe" => {
                    if matches!(tdir_clean, "l" | "r" | "u" | "d") {
                        format!(r#"<p:wipe dir="{tdir_clean}"/>"#)
                    } else {
                        "<p:wipe/>".to_string()
                    }
                }
                "split" => "<p:split/>".to_string(),
                "cut" => "<p:cut/>".to_string(),
                "wheel" => r#"<p:wheel spokes="4"/>"#.to_string(),
                "zoom" => {
                    let zdir = if tdir_clean == "out" { "out" } else { "in" };
                    format!(r#"<p:zoom dir="{zdir}"/>"#)
                }
                "blinds" => "<p:blinds/>".to_string(),
                "checker" => "<p:checker/>".to_string(),
                "dissolve" => "<p:dissolve/>".to_string(),
                "comb" => "<p:comb/>".to_string(),
                "strips" => "<p:strips/>".to_string(),
                "cover" => "<p:cover/>".to_string(),
                "pull" => "<p:pull/>".to_string(),
                "plus" => "<p:plus/>".to_string(),
                "diamond" => "<p:diamond/>".to_string(),
                "circle" => "<p:circle/>".to_string(),
                "wedge" => "<p:wedge/>".to_string(),
                "newsflash" => "<p:newsflash/>".to_string(),
                "random_bar" => "<p:randomBar/>".to_string(),
                "vortex" => r#"<p14:vortex dir="l"/>"#.to_string(),
                "cube" => r#"<p14:cube dir="l"/>"#.to_string(),
                "doors" => r#"<p14:doors dir="horz"/>"#.to_string(),
                "ripple" => r#"<p14:ripple dir="center"/>"#.to_string(),
                "honeycomb" => "<p14:honeycomb/>".to_string(),
                "glitter" => r#"<p14:glitter dir="r" pattern="hexagon"/>"#.to_string(),
                "gallery" => r#"<p14:gallery dir="l"/>"#.to_string(),
                "morph" => r#"<p159:morph option="byObject"/>"#.to_string(),
                _ => String::new(),
            };
            let trans_tag = trans_tag_owned.as_str();
            let trans_snd_xml = if !slide.transition_sound_name.trim().is_empty() {
                let snd_safe = Path::new(slide.transition_sound_name.trim())
                    .file_name()
                    .and_then(|s| s.to_str())
                    .unwrap_or("sound.wav");
                let snd_rid = format!("rId{next_rid}");
                next_rid += 1;
                srels.push_str(&format!(
                    r#"<Relationship Id="{snd_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio" Target="../media/{snd_safe}"/>"#
                ));
                format!(
                    r#"<p:sndAc><p:stSnd><p:snd r:embed="{snd_rid}" name="{}"/></p:stSnd></p:sndAc>"#,
                    xml_escape(snd_safe)
                )
            } else {
                String::new()
            };
            if !trans_tag.is_empty()
                || !trans_snd_xml.is_empty()
                || slide.advance_after_ms > 0
                || slide.disable_advance_on_click
            {
                let spd_attr = if !trans_tag.is_empty() || !trans_snd_xml.is_empty() {
                    if slide.transition_ms >= 850 {
                        r#" spd="slow""#
                    } else if slide.transition_ms > 0 && slide.transition_ms <= 300 {
                        r#" spd="fast""#
                    } else {
                        r#" spd="med""#
                    }
                } else {
                    ""
                };
                let click_attr = if slide.disable_advance_on_click {
                    r#" advClick="0""#
                } else {
                    ""
                };
                let adv_attr = if slide.advance_after_ms > 0 {
                    format!(r#" advTm="{}""#, slide.advance_after_ms)
                } else {
                    String::new()
                };
                if is_morph_transition {
                    let dur_xml_ns = if slide.transition_duration_ms > 0 {
                        r#" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main""#
                    } else {
                        ""
                    };
                    let dur_attr = if slide.transition_duration_ms > 0 {
                        format!(
                            r#" p14:dur="{}""#,
                            slide.transition_duration_ms.clamp(100, 60000)
                        )
                    } else {
                        String::new()
                    };
                    sxml.push_str(&format!(
                        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main"{dur_xml_ns} Requires="p159"><p:transition{spd_attr}{dur_attr}{click_attr}{adv_attr}><p159:morph option="byObject"/>{trans_snd_xml}</p:transition></mc:Choice><mc:Fallback><p:transition{spd_attr}{click_attr}{adv_attr}><p:fade/>{trans_snd_xml}</p:transition></mc:Fallback></mc:AlternateContent>"#
                    ));
                } else if is_p14_transition {
                    let dur_attr = if slide.transition_duration_ms > 0 {
                        format!(
                            r#" p14:dur="{}""#,
                            slide.transition_duration_ms.clamp(100, 60000)
                        )
                    } else {
                        r#" p14:dur="2000""#.to_string()
                    };
                    sxml.push_str(&format!(
                        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:transition{spd_attr}{dur_attr}{click_attr}{adv_attr}>{trans_tag}{trans_snd_xml}</p:transition></mc:Choice><mc:Fallback><p:transition{spd_attr}{click_attr}{adv_attr}><p:fade/>{trans_snd_xml}</p:transition></mc:Fallback></mc:AlternateContent>"#
                    ));
                } else if slide.transition_duration_ms > 0 {
                    let dur_ms = slide.transition_duration_ms.clamp(100, 60000);
                    let trans_inner = format!("{trans_tag}{trans_snd_xml}");
                    let choice_el = if trans_inner.is_empty() {
                        format!(r#"<p:transition p14:dur="{dur_ms}"{click_attr}{adv_attr}/>"#)
                    } else {
                        format!(
                            r#"<p:transition{spd_attr} p14:dur="{dur_ms}"{click_attr}{adv_attr}>{trans_inner}</p:transition>"#
                        )
                    };
                    let fallback_el = if trans_inner.is_empty() {
                        format!(r#"<p:transition{click_attr}{adv_attr}/>"#)
                    } else {
                        format!(
                            r#"<p:transition{spd_attr}{click_attr}{adv_attr}>{trans_inner}</p:transition>"#
                        )
                    };
                    sxml.push_str(&format!(
                        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">{choice_el}</mc:Choice><mc:Fallback>{fallback_el}</mc:Fallback></mc:AlternateContent>"#
                    ));
                } else if trans_tag.is_empty() && trans_snd_xml.is_empty() {
                    sxml.push_str(&format!(r#"<p:transition{click_attr}{adv_attr}/>"#));
                } else {
                    sxml.push_str(&format!(
                        r#"<p:transition{spd_attr}{click_attr}{adv_attr}>{trans_tag}{trans_snd_xml}</p:transition>"#
                    ));
                }
            }
            let kept_timing = if audio_media_entries.is_empty()
                && !slide.source_timing.is_empty()
                && slide.source_timing_key == slide.timing_key()
            {
                ppt_keep::write_timing(&slide.source_timing, &new_ids)
            } else {
                None
            };
            if let Some(xml) = kept_timing {
                sxml.push_str(&xml);
            } else if !animated_entries.is_empty() || !audio_media_entries.is_empty() {
                sxml.push_str(&build_timing_xml(&animated_entries, &audio_media_entries));
            }
            sxml.push_str("</p:sld>");

            if !slide.comments.is_empty() {
                let cm_rid = format!("rId{next_rid}");
                next_rid += 1;
                let _ = next_rid;
                srels.push_str(&format!(
                    r#"<Relationship Id="{cm_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments/comment{snum}.xml"/>"#
                ));
                let mut cm_xml = String::from(
                    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:cmLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">"#,
                );
                for (ci, cm) in slide.comments.iter().enumerate() {
                    let aname = if cm.author.trim().is_empty() {
                        "HMS Reviewer"
                    } else {
                        cm.author.trim()
                    };
                    let aid = author_id_map.get(aname).map(|(id, _)| *id).unwrap_or(0);
                    let dt = if cm.date.trim().is_empty() {
                        "2026-12-05T00:00:00.000"
                    } else {
                        cm.date.trim()
                    };
                    let px = (cm.x_pt.max(0.0) * 8.0).round() as i64;
                    let py = (cm.y_pt.max(0.0) * 8.0).round() as i64;
                    cm_xml.push_str(&format!(
                        r#"<p:cm authorId="{aid}" dt="{}" idx="{}"><p:pos x="{px}" y="{py}"/><p:text>{}</p:text></p:cm>"#,
                        xml_escape(dt),
                        ci + 1,
                        xml_escape(&cm.text)
                    ));
                }
                cm_xml.push_str("</p:cmLst>");
                zip.start_file(format!("ppt/comments/comment{snum}.xml"), opts)
                    .map_err(|e| e.to_string())?;
                zip.write_all(cm_xml.as_bytes())
                    .map_err(|e| e.to_string())?;
            }

            srels.push_str("</Relationships>");
            zip.start_file(format!("ppt/slides/_rels/slide{snum}.xml.rels"), opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(srels.as_bytes()).map_err(|e| e.to_string())?;
            zip.start_file(format!("ppt/slides/slide{snum}.xml"), opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(sxml.as_bytes()).map_err(|e| e.to_string())?;
        }
        zip.finish().map_err(|e| e.to_string())?;
    }
    Ok(buf)
}

pub fn extract_legacy_ppt(path: &Path) -> Result<PptDeckModel, String> {
    let f = File::open(path).map_err(|e| format!("Cannot open .ppt: {e}"))?;
    crate::ppt_legacy::read(f)
}

pub fn read_pptx_file(path: &Path) -> Result<PptDeckModel, String> {
    let data = fs::read(path).map_err(|e| format!("Read pptx failed: {e}"))?;
    read_pptx_bytes(&data)
}

pub fn write_pptx_file(deck: &PptDeckModel, path: &Path, is_template: bool) -> Result<(), String> {
    let bytes = write_pptx_bytes(deck, is_template)?;
    if let Some(p) = path.parent() {
        fs::create_dir_all(p).map_err(|e| e.to_string())?;
    }
    crate::safe_write::write_file(path, &bytes).map_err(|e| format!("Write pptx failed: {e}"))
}

const DEFAULT_PRES_PROPS_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>"#;

const DEFAULT_VIEW_PROPS_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:gridSpacing cx="76200" cy="76200"/></p:viewPr>"#;

const DEFAULT_TABLE_STYLES_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>"#;

const DEFAULT_PPT_THEME_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="HMS-ESHOW">
  <a:themeElements>
    <a:clrScheme name="Office"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="C43E1C"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>
    <a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>
    <a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="38100"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>
  </a:themeElements>
  <a:objectDefaults/>
  <a:extraClrSchemeLst/>
</a:theme>"#;

/// Canonical 11 PowerPoint 16 slide layouts matching Microsoft PowerPoint slideMaster1.xml order.
const PPT16_LAYOUT_DEFS: [(&str, &str, &str); 11] = [
    ("title", "title", "Title Slide"),
    ("content", "obj", "Title and Content"),
    ("section", "secHead", "Section Header"),
    ("two_col", "twoObj", "Two Content"),
    ("comparison", "twoTxTwoObj", "Comparison"),
    ("title_only", "titleOnly", "Title Only"),
    ("blank", "blank", "Blank"),
    ("content_caption", "objTx", "Content with Caption"),
    ("picture_caption", "picTx", "Picture with Caption"),
    ("vert_text", "vertTx", "Title and Vertical Text"),
    ("vert_title", "vertTitleAndTx", "Vertical Title and Text"),
];

fn layout_num_for_type(lt: &str) -> usize {
    let clean = lt.trim().to_ascii_lowercase();
    if clean.is_empty() {
        return 7; // Blank default for freeform slides
    }
    for (idx, &(key, ooxml_type, _)) in PPT16_LAYOUT_DEFS.iter().enumerate() {
        if clean == key || clean == ooxml_type.to_ascii_lowercase() {
            return idx + 1;
        }
    }
    match clean.as_str() {
        "title_content" | "titleandcontent" => 2,
        "section_header" | "sectionheader" => 3,
        "two_content" | "twocontent" | "two_column" => 4,
        "titleonly" => 6,
        _ => 7,
    }
}

fn layout_type_from_filename(path: &str) -> &'static str {
    let fname = Path::new(path)
        .file_name()
        .and_then(|s| s.to_str())
        .unwrap_or("");
    if let Some(num) = fname
        .strip_prefix("slideLayout")
        .and_then(|s| s.strip_suffix(".xml"))
        .and_then(|s| s.parse::<usize>().ok())
    {
        if (1..=PPT16_LAYOUT_DEFS.len()).contains(&num) {
            return PPT16_LAYOUT_DEFS[num - 1].0;
        }
    }
    "blank"
}

fn parse_slide_layout_type(xml: &str, fallback_path: &str) -> String {
    let mut r = Reader::from_str(xml);
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                if e.name().as_ref() == "p:sldLayout" {
                    if let Some(t) = parse_attr(e, "type") {
                        // "tx" is "Title and Text", the old name of "Title and Content"
                        let tl = match t.trim().to_ascii_lowercase().as_str() {
                            "tx" => "obj".to_string(),
                            other => other.to_string(),
                        };
                        for &(key, ooxml_type, _) in &PPT16_LAYOUT_DEFS {
                            if tl == ooxml_type.to_ascii_lowercase() || tl == key {
                                return key.to_string();
                            }
                        }
                        if !tl.is_empty() {
                            return tl;
                        }
                    }
                    break;
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    layout_type_from_filename(fallback_path).to_string()
}

fn build_slide_layout_xml(ooxml_type: &str, disp_name: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="{}" preserve="1">
  <p:cSld name="{}"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>
</p:sldLayout>"#,
        xml_escape(ooxml_type),
        xml_escape(disp_name)
    )
}

const DEFAULT_SLIDE_MASTER_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/><p:sldLayoutId id="2147483650" r:id="rId2"/><p:sldLayoutId id="2147483651" r:id="rId3"/><p:sldLayoutId id="2147483652" r:id="rId4"/><p:sldLayoutId id="2147483653" r:id="rId5"/><p:sldLayoutId id="2147483654" r:id="rId6"/><p:sldLayoutId id="2147483655" r:id="rId7"/><p:sldLayoutId id="2147483656" r:id="rId8"/><p:sldLayoutId id="2147483657" r:id="rId9"/><p:sldLayoutId id="2147483658" r:id="rId10"/><p:sldLayoutId id="2147483659" r:id="rId11"/></p:sldLayoutIdLst>
  <p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>
</p:sldMaster>"#;

const DEFAULT_CHART_COLORS_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" meth="cycle" id="10"><a:schemeClr val="accent1"/><a:schemeClr val="accent2"/><a:schemeClr val="accent3"/><a:schemeClr val="accent4"/><a:schemeClr val="accent5"/><a:schemeClr val="accent6"/><cs:variation/><cs:variation><a:lumMod val="60000"/></cs:variation><cs:variation><a:lumMod val="80000"/><a:lumOff val="20000"/></cs:variation><cs:variation><a:lumMod val="80000"/></cs:variation><cs:variation><a:lumMod val="60000"/><a:lumOff val="40000"/></cs:variation><cs:variation><a:lumMod val="50000"/></cs:variation></cs:colorStyle>"#;

const DEFAULT_CHART_STYLE_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" id="227"><cs:axisTitle><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:axisTitle><cs:categoryAxis><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:categoryAxis><cs:chartArea><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:chartArea><cs:dataLabel><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:dataLabel><cs:dataLabelCallout><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="dk1"/></cs:fontRef></cs:dataLabelCallout><cs:dataPoint><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:dataPoint><cs:dataPoint3D><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:dataPoint3D><cs:dataPointLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:dataPointLine><cs:dataPointMarker><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:dataPointMarker><cs:dataPointMarkerLayout symbol="circle" size="5"/><cs:dataPointWireframe><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:dataPointWireframe><cs:dataTable><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:dataTable><cs:downBar><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:downBar><cs:dropLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:dropLine><cs:errorBar><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:errorBar><cs:floor><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:floor><cs:gridlineMajor><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:gridlineMajor><cs:gridlineMinor><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:gridlineMinor><cs:hiLoLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:hiLoLine><cs:leaderLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:leaderLine><cs:legend><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:legend><cs:plotArea><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:plotArea><cs:plotArea3D><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:plotArea3D><cs:seriesAxis><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:seriesAxis><cs:seriesLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:seriesLine><cs:title><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:title><cs:trendline><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:trendline><cs:trendlineLabel><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:trendlineLabel><cs:upBar><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:upBar><cs:valueAxis><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:valueAxis><cs:wall><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:wall></cs:chartStyle>"#;

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn pptx_roundtrip_preserves_slides_shapes_tables_notes_and_transition() {
        let deck = PptDeckModel {
            slides: vec![PptSlide {
                bg_color: "#F8FAFC".into(),
                transition: "fade".into(),
                notes: "Ghi chú thuyết trình".into(),
                elements: vec![
                    PptElement {
                        id: "title1".into(),
                        kind: "textbox".into(),
                        x_pt: 60.0,
                        y_pt: 40.0,
                        w_pt: 780.0,
                        h_pt: 80.0,
                        text: "HMS-ESHOW Slide Demo".into(),
                        bold: true,
                        font_size_pt: 32.0,
                        text_color: "#C43E1C".into(),
                        align: "center".into(),
                        ..Default::default()
                    },
                    PptElement {
                        id: "box1".into(),
                        kind: "roundRect".into(),
                        x_pt: 80.0,
                        y_pt: 150.0,
                        w_pt: 300.0,
                        h_pt: 120.0,
                        text: "Nội dung khối".into(),
                        fill_color: "#FCECE7".into(),
                        stroke_color: "#C43E1C".into(),
                        ..Default::default()
                    },
                    PptElement {
                        id: "tbl1".into(),
                        kind: "table".into(),
                        x_pt: 420.0,
                        y_pt: 150.0,
                        w_pt: 420.0,
                        h_pt: 180.0,
                        table_rows: vec![
                            vec!["Tên".into(), "Giá trị".into()],
                            vec!["Mục A".into(), "100".into()],
                        ],
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.slides.len(), 1);
        assert_eq!(back.slides[0].transition, "fade");
        assert_eq!(back.slides[0].notes, "Ghi chú thuyết trình");
        assert_eq!(back.slides[0].elements.len(), 3);
        assert_eq!(back.slides[0].elements[0].text, "HMS-ESHOW Slide Demo");
        assert_eq!(back.slides[0].elements[2].table_rows[1][1], "100");
    }

    #[test]
    fn pptx_roundtrip_preserves_rotation_animation_and_docprops() {
        let deck = PptDeckModel {
            slides: vec![PptSlide {
                elements: vec![PptElement {
                    id: "rot1".into(),
                    kind: "roundRect".into(),
                    x_pt: 120.0,
                    y_pt: 120.0,
                    w_pt: 240.0,
                    h_pt: 90.0,
                    text: "Animated Box".into(),
                    fill_color: "#FCECE7".into(),
                    animation: "fly".into(),
                    rotation_deg: 22.5,
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        assert!(archive.by_name("docProps/core.xml").is_ok());
        assert!(archive.by_name("docProps/app.xml").is_ok());
        let slide_xml = read_zip_text(&mut archive, "ppt/slides/slide1.xml").unwrap();
        assert!(slide_xml.contains("<p:timing>"));
        assert!(slide_xml.contains(r#"presetID="2""#));
        assert!(slide_xml.contains(r#"<p:spTgt spid="2"/>"#));
        // Also prove external PowerPoint .pptx (without descr attribute) parses <p:timing>
        let stripped = slide_xml.replace(r#" descr="hms:anim=fly""#, "");
        let parsed_ext = parse_slide_xml(&stripped, &HashMap::new(), &HashMap::new()).unwrap();
        assert_eq!(parsed_ext.elements[0].animation, "fly");
        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.slides[0].elements[0].animation, "fly");
        assert!((back.slides[0].elements[0].rotation_deg - 22.5).abs() < 0.05);
    }

    #[test]
    fn pptx_roundtrip_preserves_bullets_slide_number_and_footer() {
        let deck = PptDeckModel {
            slides: vec![PptSlide {
                show_slide_number: true,
                footer_text: "HMS-ESHOW 2026".into(),
                elements: vec![PptElement {
                    id: "b1".into(),
                    kind: "textbox".into(),
                    x_pt: 72.0,
                    y_pt: 120.0,
                    w_pt: 600.0,
                    h_pt: 200.0,
                    text: "• Mục một\n• Mục hai\nDòng thường".into(),
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let slide_xml = read_zip_text(&mut archive, "ppt/slides/slide1.xml").unwrap();
        assert!(slide_xml.contains(r#"<a:buChar char="•"/>"#));
        assert!(slide_xml.contains(r#"type="sldNum""#));
        assert!(slide_xml.contains(r#"type="slidenum""#));
        assert!(slide_xml.contains(r#"type="ftr""#));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert!(back.slides[0].show_slide_number);
        assert_eq!(back.slides[0].footer_text, "HMS-ESHOW 2026");
        assert_eq!(back.slides[0].elements.len(), 1);
        assert_eq!(
            back.slides[0].elements[0].text,
            "• Mục một\n• Mục hai\nDòng thường"
        );
    }

    #[test]
    fn pptx_roundtrip_preserves_hidden_slide_and_styled_table() {
        let deck = PptDeckModel {
            slides: vec![PptSlide {
                hidden: true,
                elements: vec![PptElement {
                    id: "t1".into(),
                    kind: "table".into(),
                    x_pt: 72.0,
                    y_pt: 72.0,
                    w_pt: 500.0,
                    h_pt: 140.0,
                    table_rows: vec![
                        vec!["Hạng mục".into(), "Kết quả".into()],
                        vec!["Đợt 8".into(), "Đạt".into()],
                    ],
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let sxml = read_zip_text(&mut archive, "ppt/slides/slide1.xml").unwrap();
        assert!(sxml.contains(r#"show="0""#));
        assert!(sxml.contains(r#"<a:solidFill><a:srgbClr val="C43E1C"/></a:solidFill>"#));
        assert!(sxml.contains("<a:lnB "));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert!(back.slides[0].hidden);
        assert_eq!(back.slides[0].elements[0].table_rows[1][1], "Đạt");
    }

    #[test]
    fn pptx_roundtrip_preserves_gradient_bg_and_shape_hyperlink() {
        let deck = PptDeckModel {
            slides: vec![PptSlide {
                bg_color: "#F8F2FD".into(),
                bg_gradient_end: "#F0E8E2".into(),
                elements: vec![PptElement {
                    id: "cta1".into(),
                    kind: "roundRect".into(),
                    x_pt: 120.0,
                    y_pt: 180.0,
                    w_pt: 280.0,
                    h_pt: 70.0,
                    text: "Truy cập HMS".into(),
                    fill_color: "#C43E1C".into(),
                    text_color: "#FFFFFF".into(),
                    hyperlink: "https://hms.pro.vn/".into(),
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let sxml = read_zip_text(&mut archive, "ppt/slides/slide1.xml").unwrap();
        let srels = read_zip_text(&mut archive, "ppt/slides/_rels/slide1.xml.rels").unwrap();
        assert!(sxml.contains("<a:gradFill "));
        assert!(sxml.contains(r#"val="F8F2FD""#));
        assert!(sxml.contains(r#"val="F0E8E2""#));
        assert!(sxml.contains("<a:hlinkClick "));
        assert!(srels.contains(r#"Target="https://hms.pro.vn/""#));
        assert!(srels.contains(r#"TargetMode="External""#));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.slides[0].bg_color.to_uppercase(), "#F8F2FD");
        assert_eq!(back.slides[0].bg_gradient_end.to_uppercase(), "#F0E8E2");
        assert_eq!(back.slides[0].elements[0].hyperlink, "https://hms.pro.vn/");
    }

    #[test]
    fn pptx_roundtrip_preserves_underline_shadow_and_dashed_outline() {
        let deck = PptDeckModel {
            slides: vec![PptSlide {
                elements: vec![PptElement {
                    id: "card1".into(),
                    kind: "roundRect".into(),
                    x_pt: 100.0,
                    y_pt: 120.0,
                    w_pt: 300.0,
                    h_pt: 90.0,
                    text: "Nổi bật gạch chân".into(),
                    underline: true,
                    fill_color: "#FFF4EE".into(),
                    stroke_color: "#C43E1C".into(),
                    stroke_pt: 2.0,
                    stroke_dash: "dash".into(),
                    shadow: true,
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let sxml = read_zip_text(&mut archive, "ppt/slides/slide1.xml").unwrap();
        assert!(sxml.contains(r#"u="sng""#));
        assert!(sxml.contains(r#"<a:prstDash val="dash"/>"#));
        assert!(sxml.contains("<a:outerShdw "));

        let back = read_pptx_bytes(&bytes).unwrap();
        let el = &back.slides[0].elements[0];
        assert_eq!(el.kind, "roundRect");
        assert!(el.underline);
        assert!(el.shadow);
        assert_eq!(el.stroke_dash, "dash");
        assert_eq!(el.fill_color.to_uppercase(), "#FFF4EE");
    }

    #[test]
    fn pptx_roundtrip_preserves_valign_fill_alpha_strike_trans_speed_and_core_props() {
        let deck = PptDeckModel {
            doc_title: "Deck Vòng 11".into(),
            doc_author: "HMS Studio".into(),
            doc_subject: "Báo cáo".into(),
            slides: vec![PptSlide {
                transition: "fade".into(),
                transition_ms: 1000,
                elements: vec![PptElement {
                    id: "v1".into(),
                    kind: "roundRect".into(),
                    x_pt: 80.0,
                    y_pt: 100.0,
                    w_pt: 320.0,
                    h_pt: 120.0,
                    text: "Căn giữa dọc & gạch ngang".into(),
                    strike: true,
                    vertical_align: "middle".into(),
                    fill_color: "#C43E1C".into(),
                    fill_opacity: 0.70,
                    text_color: "#FFFFFF".into(),
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let sxml = read_zip_text(&mut archive, "ppt/slides/slide1.xml").unwrap();
        let cxml = read_zip_text(&mut archive, "docProps/core.xml").unwrap();
        assert!(sxml.contains(r#"anchor="ctr""#));
        assert!(sxml.contains(r#"<a:alpha val="70000"/>"#));
        assert!(sxml.contains(r#"strike="sngStrike""#));
        assert!(sxml.contains(r#"<p:transition spd="slow">"#));
        assert!(cxml.contains("<dc:title>Deck Vòng 11</dc:title>"));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.doc_title, "Deck Vòng 11");
        assert_eq!(back.doc_author, "HMS Studio");
        assert_eq!(back.slides[0].transition_ms, 1000);
        let el = &back.slides[0].elements[0];
        assert!(el.strike);
        assert_eq!(el.vertical_align, "middle");
        assert!((el.fill_opacity - 0.70).abs() < 0.02);
    }

    #[test]
    fn pptx_roundtrip_preserves_line_spacing_flip_h_and_advance_after_ms() {
        let deck = PptDeckModel {
            slides: vec![PptSlide {
                transition: "fade".into(),
                transition_ms: 1000,
                advance_after_ms: 5000,
                elements: vec![PptElement {
                    id: "fl1".into(),
                    kind: "rightArrow".into(),
                    x_pt: 90.0,
                    y_pt: 110.0,
                    w_pt: 320.0,
                    h_pt: 110.0,
                    text: "Dòng một\nDòng hai".into(),
                    line_spacing: 1.5,
                    flip_h: true,
                    fill_color: "#C43E1C".into(),
                    text_color: "#FFFFFF".into(),
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let sxml = read_zip_text(&mut archive, "ppt/slides/slide1.xml").unwrap();
        assert!(sxml.contains(r#"flipH="1""#));
        assert!(sxml.contains(r#"<a:lnSpc><a:spcPct val="150000"/></a:lnSpc>"#));
        assert!(sxml.contains(r#"advTm="5000""#));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.slides[0].advance_after_ms, 5000);
        let el = &back.slides[0].elements[0];
        assert!(el.flip_h);
        assert!((el.line_spacing - 1.5).abs() < 0.02);
    }

    #[test]
    fn pptx_roundtrip_preserves_flip_v_all_caps_space_after_and_gradient_angle() {
        let deck = PptDeckModel {
            slides: vec![PptSlide {
                bg_color: "#FDF2F8".into(),
                bg_gradient_end: "#E0F2FE".into(),
                bg_gradient_angle_deg: 135.0,
                elements: vec![PptElement {
                    id: "fv1".into(),
                    kind: "triangle".into(),
                    x_pt: 120.0,
                    y_pt: 100.0,
                    w_pt: 280.0,
                    h_pt: 130.0,
                    text: "Tiêu đề hoa\nĐoạn cách sau 12pt".into(),
                    all_caps: true,
                    space_after_pt: 12.0,
                    flip_v: true,
                    fill_color: "#C43E1C".into(),
                    text_color: "#FFFFFF".into(),
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let sxml = read_zip_text(&mut archive, "ppt/slides/slide1.xml").unwrap();
        assert!(sxml.contains(r#"flipV="1""#));
        assert!(sxml.contains(r#"cap="all""#));
        assert!(sxml.contains(r#"<a:spcAft><a:spcPts val="1200"/></a:spcAft>"#));
        assert!(sxml.contains(r#"<a:lin ang="8100000" scaled="1"/>"#));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert!((back.slides[0].bg_gradient_angle_deg - 135.0).abs() < 0.5);
        let el = &back.slides[0].elements[0];
        assert!(el.flip_v);
        assert!(el.all_caps);
        assert!((el.space_after_pt - 12.0).abs() < 0.1);
    }

    #[test]
    fn pptx_roundtrip_preserves_char_spacing_space_before_and_numbered_list() {
        let deck = PptDeckModel {
            slides: vec![PptSlide {
                elements: vec![PptElement {
                    id: "nl1".into(),
                    kind: "roundRect".into(),
                    x_pt: 80.0,
                    y_pt: 80.0,
                    w_pt: 440.0,
                    h_pt: 160.0,
                    text: "Bước 1: Phân tích\nBước 2: Kiểm chứng".into(),
                    char_spacing_pt: 3.0,
                    space_before_pt: 8.0,
                    space_after_pt: 6.0,
                    list_kind: "numbered".into(),
                    fill_color: "#EFF6FF".into(),
                    text_color: "#1F1F1F".into(),
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let sxml = read_zip_text(&mut archive, "ppt/slides/slide1.xml").unwrap();
        assert!(sxml.contains(r#"spc="300""#));
        assert!(sxml.contains(r#"<a:spcBef><a:spcPts val="800"/></a:spcBef>"#));
        assert!(sxml.contains(r#"<a:buAutoNum type="arabicPeriod"/>"#));

        let back = read_pptx_bytes(&bytes).unwrap();
        let el = &back.slides[0].elements[0];
        assert!((el.char_spacing_pt - 3.0).abs() < 0.05);
        assert!((el.space_before_pt - 8.0).abs() < 0.1);
        assert_eq!(el.list_kind, "numbered");
        assert!(el.text.contains("Bước 1: Phân tích"));
        assert!(!el.text.contains("• Bước 1"));
    }

    #[test]
    fn pptx_roundtrip_preserves_shape_gradient_text_shadow_columns_date_section_and_arrow() {
        let deck = PptDeckModel {
            slides: vec![
                PptSlide {
                    section_title: "Mở đầu R15".into(),
                    date_text: "2026-12-04".into(),
                    footer_text: "HMS-ESHOW R15".into(),
                    show_slide_number: true,
                    elements: vec![
                        PptElement {
                            id: "sg1".into(),
                            kind: "roundRect".into(),
                            x_pt: 60.0,
                            y_pt: 60.0,
                            w_pt: 440.0,
                            h_pt: 180.0,
                            text: "Cột trái\nCột phải có bóng chữ".into(),
                            fill_color: "#1144AA".into(),
                            fill_gradient_end: "#CCEEFF".into(),
                            fill_gradient_angle_deg: 45.0,
                            text_shadow: true,
                            text_columns: 2,
                            text_color: "#FFFFFF".into(),
                            ..Default::default()
                        },
                        PptElement {
                            id: "ln1".into(),
                            kind: "line".into(),
                            x_pt: 60.0,
                            y_pt: 280.0,
                            w_pt: 300.0,
                            h_pt: 10.0,
                            stroke_color: "#C43E1C".into(),
                            stroke_pt: 2.0,
                            end_arrow: true,
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                },
                PptSlide {
                    section_title: "Chi tiết R15".into(),
                    ..Default::default()
                },
            ],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let pxml = read_zip_text(&mut archive, "ppt/presentation.xml").unwrap();
        assert!(pxml.contains("p14:sectionLst"));
        assert!(pxml.contains("Mở đầu R15"));
        assert!(pxml.contains("Chi tiết R15"));
        let sxml = read_zip_text(&mut archive, "ppt/slides/slide1.xml").unwrap();
        assert!(sxml.contains("<a:gradFill"));
        assert!(sxml.contains(r#"numCol="2""#));
        assert!(sxml.contains("<a:outerShdw"));
        assert!(sxml.contains(r#"type="dt""#));
        assert!(sxml.contains(r#"<a:tailEnd type="triangle"/>"#));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.slides[0].section_title, "Mở đầu R15");
        assert_eq!(back.slides[1].section_title, "Chi tiết R15");
        assert_eq!(back.slides[0].date_text, "2026-12-04");
        let e0 = &back.slides[0].elements[0];
        assert_eq!(e0.fill_color.to_uppercase(), "#1144AA");
        assert_eq!(e0.fill_gradient_end.to_uppercase(), "#CCEEFF");
        assert!((e0.fill_gradient_angle_deg - 45.0).abs() < 0.5);
        assert!(e0.text_shadow);
        assert_eq!(e0.text_columns, 2);
        let e1 = &back.slides[0].elements[1];
        assert!(e1.end_arrow);
    }

    #[test]
    fn pptx_roundtrip_preserves_roundrect_adj_margins_double_arrow_slide_jump_and_thumbnail() {
        let fake_jpg = B64.encode([0xFFu8, 0xD8, 0xFF, 0xE0, 0x00, 0x10, 0xFF, 0xD9]);
        let deck = PptDeckModel {
            thumbnail_b64: fake_jpg.clone(),
            slides: vec![
                PptSlide {
                    elements: vec![
                        PptElement {
                            id: "rr1".into(),
                            kind: "roundRect".into(),
                            x_pt: 60.0,
                            y_pt: 60.0,
                            w_pt: 240.0,
                            h_pt: 100.0,
                            text: "Rounded Box R16".into(),
                            corner_radius_pct: 25.0,
                            margin_left_pt: 18.0,
                            margin_right_pt: 18.0,
                            margin_top_pt: 12.0,
                            margin_bottom_pt: 12.0,
                            hyperlink: "slide:2".into(),
                            ..Default::default()
                        },
                        PptElement {
                            id: "ln2".into(),
                            kind: "line".into(),
                            x_pt: 60.0,
                            y_pt: 220.0,
                            w_pt: 300.0,
                            h_pt: 0.0,
                            stroke_color: "#185ABD".into(),
                            start_arrow: true,
                            end_arrow: true,
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                },
                PptSlide {
                    elements: vec![PptElement {
                        id: "t2".into(),
                        kind: "textbox".into(),
                        text: "Target Slide 2".into(),
                        ..Default::default()
                    }],
                    ..Default::default()
                },
            ],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        assert!(archive.by_name("docProps/thumbnail.jpeg").is_ok());
        let root_rels = read_zip_text(&mut archive, "_rels/.rels").unwrap();
        assert!(root_rels.contains("metadata/thumbnail"));
        let s1rels = read_zip_text(&mut archive, "ppt/slides/_rels/slide1.xml.rels").unwrap();
        assert!(s1rels.contains(r#"Target="slide2.xml""#));
        assert!(!s1rels.contains(r#"Target="slide2.xml" TargetMode="External""#));
        let s1xml = read_zip_text(&mut archive, "ppt/slides/slide1.xml").unwrap();
        assert!(s1xml.contains(r#"action="ppaction://hlinksldjump""#));
        assert!(s1xml.contains(r#"<a:gd name="adj" fmla="val 25000"/>"#));
        assert!(s1xml.contains(r#"lIns="228600""#));
        assert!(s1xml.contains(r#"tIns="152400""#));
        assert!(s1xml.contains(r#"<a:headEnd type="triangle"/>"#));
        assert!(s1xml.contains(r#"<a:tailEnd type="triangle"/>"#));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.thumbnail_b64, fake_jpg);
        let e0 = &back.slides[0].elements[0];
        assert_eq!(e0.kind, "roundRect");
        assert!((e0.corner_radius_pct - 25.0).abs() < 0.2);
        assert!((e0.margin_left_pt - 18.0).abs() < 0.2);
        assert!((e0.margin_top_pt - 12.0).abs() < 0.2);
        assert_eq!(e0.hyperlink, "slide:2");
        let e1 = &back.slides[0].elements[1];
        assert!(e1.start_arrow);
        assert!(e1.end_arrow);
    }

    #[test]
    fn pptx_emits_all_11_office16_slide_layouts_and_roundtrips_layout_type() {
        let deck = PptDeckModel {
            slides: vec![
                PptSlide {
                    layout_type: "title".into(),
                    elements: vec![PptElement {
                        id: "t1".into(),
                        text: "Cover".into(),
                        ..Default::default()
                    }],
                    ..Default::default()
                },
                PptSlide {
                    layout_type: "two_col".into(),
                    elements: vec![PptElement {
                        id: "t2".into(),
                        text: "Compare".into(),
                        ..Default::default()
                    }],
                    ..Default::default()
                },
            ],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        for i in 1..=11 {
            assert!(archive
                .by_name(&format!("ppt/slideLayouts/slideLayout{i}.xml"))
                .is_ok());
            assert!(archive
                .by_name(&format!("ppt/slideLayouts/_rels/slideLayout{i}.xml.rels"))
                .is_ok());
        }
        let s1r = read_zip_text(&mut archive, "ppt/slides/_rels/slide1.xml.rels").unwrap();
        let s2r = read_zip_text(&mut archive, "ppt/slides/_rels/slide2.xml.rels").unwrap();
        assert!(s1r.contains("slideLayout1.xml"));
        assert!(s2r.contains("slideLayout4.xml"));
        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.slides[0].layout_type, "title");
        assert_eq!(back.slides[1].layout_type, "two_col");
    }

    #[test]
    fn r18_comments_classic_modern_and_transition_dir_roundtrip() {
        let deck = PptDeckModel {
            slides: vec![PptSlide {
                transition: "wipe".into(),
                transition_dir: "r".into(),
                elements: vec![PptElement {
                    id: "t1".into(),
                    text: "Slide R18".into(),
                    ..Default::default()
                }],
                comments: vec![PptComment {
                    author: "HMS Reviewer".into(),
                    initials: "HR".into(),
                    text: "Kiểm tra biểu đồ doanh thu".into(),
                    x_pt: 120.0,
                    y_pt: 90.0,
                    date: "2026-12-05T01:00:00.000".into(),
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        assert!(archive.by_name("ppt/commentAuthors.xml").is_ok());
        assert!(archive.by_name("ppt/comments/comment1.xml").is_ok());
        let s1xml = read_zip_text(&mut archive, "ppt/slides/slide1.xml").unwrap();
        assert!(s1xml.contains(r#"<p:wipe dir="r"/>"#));
        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.slides[0].transition, "wipe");
        assert_eq!(back.slides[0].transition_dir, "r");
        assert_eq!(back.slides[0].comments.len(), 1);
        assert_eq!(back.slides[0].comments[0].author, "HMS Reviewer");
        assert_eq!(
            back.slides[0].comments[0].text,
            "Kiểm tra biểu đồ doanh thu"
        );
        assert!((back.slides[0].comments[0].x_pt - 120.0).abs() < 0.5);

        // Also verify Office 16 modernComment XML parsing
        let modern_auth = r#"<p188:authorLst xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main"><p188:author id="{AUTH-1}" name="Sáng HMS" initials="SH"/></p188:authorLst>"#;
        let modern_cm = r#"<p188:cmLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main"><p188:cm id="{CM-1}" authorId="{AUTH-1}" created="2026-12-05T01:00:00"><p188:pos x="1524000" y="1143000"/><p188:txBody><a:p><a:r><a:t>Góp ý bản Office 16</a:t></a:r></a:p></p188:txBody></p188:cm></p188:cmLst>"#;
        let auth_map = parse_modern_comment_authors(modern_auth);
        let parsed_mod = parse_modern_slide_comments(modern_cm, &auth_map);
        assert_eq!(parsed_mod.len(), 1);
        assert_eq!(parsed_mod[0].author, "Sáng HMS");
        assert_eq!(parsed_mod[0].initials, "SH");
        assert_eq!(parsed_mod[0].text, "Góp ý bản Office 16");
        assert!((parsed_mod[0].x_pt - 120.0).abs() < 0.5);
    }

    #[test]
    fn r19_native_ooxml_charts_and_theme_accent_roundtrip() {
        let deck = PptDeckModel {
            theme_accent: "#185ABD".into(),
            slides: vec![PptSlide {
                elements: vec![
                    PptElement {
                        id: "cht1".into(),
                        kind: "chart".into(),
                        x_pt: 60.0,
                        y_pt: 80.0,
                        w_pt: 440.0,
                        h_pt: 280.0,
                        chart: Some(PptChartData {
                            chart_type: "bar".into(),
                            title: "Doanh thu HMS 2026".into(),
                            categories: vec!["Q1".into(), "Q2".into(), "Q3".into(), "Q4".into()],
                            series: vec![
                                PptChartSeries {
                                    name: "Mục tiêu".into(),
                                    values: vec![120.0, 150.0, 180.0, 210.0],
                                    color: "#185ABD".into(),
                                    smooth: false,
                                    ..Default::default()
                                },
                                PptChartSeries {
                                    name: "Thực tế".into(),
                                    values: vec![135.0, 162.0, 195.0, 240.0],
                                    color: "#C43E1C".into(),
                                    smooth: false,
                                    ..Default::default()
                                },
                            ],
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                    PptElement {
                        id: "cht2".into(),
                        kind: "chart".into(),
                        x_pt: 520.0,
                        y_pt: 80.0,
                        w_pt: 380.0,
                        h_pt: 280.0,
                        chart: Some(PptChartData {
                            chart_type: "pie".into(),
                            title: "Cơ cấu gói".into(),
                            categories: vec!["Pro".into(), "Team".into(), "Enterprise".into()],
                            series: vec![PptChartSeries {
                                name: "Tỷ trọng".into(),
                                values: vec![55.0, 30.0, 15.0],
                                color: "#0F766E".into(),
                                smooth: false,
                                ..Default::default()
                            }],
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        assert!(archive.by_name("ppt/charts/chart1.xml").is_ok());
        assert!(archive.by_name("ppt/charts/chart2.xml").is_ok());
        let ct_xml = read_zip_text(&mut archive, "[Content_Types].xml").unwrap();
        assert!(ct_xml.contains("/ppt/charts/chart1.xml"));
        assert!(ct_xml.contains("/ppt/charts/chart2.xml"));
        let th_xml = read_zip_text(&mut archive, "ppt/theme/theme1.xml").unwrap();
        assert!(th_xml.contains(r#"<a:accent1><a:srgbClr val="185ABD"/></a:accent1>"#));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.theme_accent.to_uppercase(), "#185ABD");
        assert_eq!(back.slides[0].elements.len(), 2);
        let c1 = back.slides[0].elements[0]
            .chart
            .as_ref()
            .expect("bar chart");
        assert_eq!(c1.chart_type, "bar");
        assert_eq!(c1.title, "Doanh thu HMS 2026");
        assert_eq!(c1.categories, vec!["Q1", "Q2", "Q3", "Q4"]);
        assert_eq!(c1.series.len(), 2);
        assert_eq!(c1.series[1].name, "Thực tế");
        assert!((c1.series[1].values[3] - 240.0).abs() < 0.01);
        let c2 = back.slides[0].elements[1]
            .chart
            .as_ref()
            .expect("pie chart");
        assert_eq!(c2.chart_type, "pie");
        assert_eq!(c2.title, "Cơ cấu gói");
        assert_eq!(c2.series[0].values, vec![55.0, 30.0, 15.0]);
    }

    #[test]
    fn r20_extended_charts_data_labels_and_alt_text_roundtrip() {
        let deck = PptDeckModel {
            slides: vec![PptSlide {
                elements: vec![
                    PptElement {
                        id: "ch_h".into(),
                        kind: "chart".into(),
                        x_pt: 30.0,
                        y_pt: 80.0,
                        w_pt: 300.0,
                        h_pt: 240.0,
                        alt_text: "Biểu đồ thanh ngang tiến độ".into(),
                        chart: Some(PptChartData {
                            chart_type: "bar_h".into(),
                            title: "Tiến độ khu vực".into(),
                            categories: vec!["Bắc".into(), "Trung".into(), "Nam".into()],
                            series: vec![PptChartSeries {
                                name: "Hoàn thành".into(),
                                values: vec![85.0, 72.0, 94.0],
                                color: "#185ABD".into(),
                                smooth: false,
                                ..Default::default()
                            }],
                            show_data_labels: true,
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                    PptElement {
                        id: "ch_a".into(),
                        kind: "chart".into(),
                        x_pt: 340.0,
                        y_pt: 80.0,
                        w_pt: 300.0,
                        h_pt: 240.0,
                        chart: Some(PptChartData {
                            chart_type: "area".into(),
                            title: "Lưu lượng truy cập".into(),
                            categories: vec!["T1".into(), "T2".into(), "T3".into()],
                            series: vec![PptChartSeries {
                                name: "Phiên".into(),
                                values: vec![120.0, 190.0, 260.0],
                                color: "#0F766E".into(),
                                smooth: false,
                                ..Default::default()
                            }],
                            show_data_labels: false,
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                    PptElement {
                        id: "ch_d".into(),
                        kind: "chart".into(),
                        x_pt: 650.0,
                        y_pt: 80.0,
                        w_pt: 280.0,
                        h_pt: 240.0,
                        chart: Some(PptChartData {
                            chart_type: "doughnut".into(),
                            title: "Phân bổ ngân sách".into(),
                            categories: vec!["R&D".into(), "Vận hành".into(), "QA".into()],
                            series: vec![PptChartSeries {
                                name: "Ngân sách".into(),
                                values: vec![50.0, 30.0, 20.0],
                                color: "#C43E1C".into(),
                                smooth: false,
                                ..Default::default()
                            }],
                            show_data_labels: true,
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.slides[0].elements.len(), 3);
        assert_eq!(
            back.slides[0].elements[0].alt_text,
            "Biểu đồ thanh ngang tiến độ"
        );
        let ch0 = back.slides[0].elements[0].chart.as_ref().unwrap();
        assert_eq!(ch0.chart_type, "bar_h");
        assert!(ch0.show_data_labels);
        let ch1 = back.slides[0].elements[1].chart.as_ref().unwrap();
        assert_eq!(ch1.chart_type, "area");
        assert!(!ch1.show_data_labels);
        let ch2 = back.slides[0].elements[2].chart.as_ref().unwrap();
        assert_eq!(ch2.chart_type, "doughnut");
        assert!(ch2.show_data_labels);
    }

    #[test]
    fn r21_stacked_percent_scatter_charts_loop_and_category_roundtrip() {
        let deck = PptDeckModel {
            doc_category: "Executive Deck".into(),
            slideshow_loop: true,
            slides: vec![PptSlide {
                elements: vec![
                    PptElement {
                        id: "ch_st".into(),
                        kind: "chart".into(),
                        x_pt: 20.0,
                        y_pt: 70.0,
                        w_pt: 300.0,
                        h_pt: 230.0,
                        chart: Some(PptChartData {
                            chart_type: "bar_stacked".into(),
                            title: "Doanh thu xếp chồng".into(),
                            categories: vec!["Q1".into(), "Q2".into(), "Q3".into()],
                            series: vec![
                                PptChartSeries {
                                    name: "Bắc".into(),
                                    values: vec![40.0, 55.0, 70.0],
                                    color: "#185ABD".into(),
                                    smooth: false,
                                    ..Default::default()
                                },
                                PptChartSeries {
                                    name: "Nam".into(),
                                    values: vec![30.0, 45.0, 50.0],
                                    color: "#C43E1C".into(),
                                    smooth: false,
                                    ..Default::default()
                                },
                            ],
                            show_data_labels: true,
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                    PptElement {
                        id: "ch_pc".into(),
                        kind: "chart".into(),
                        x_pt: 330.0,
                        y_pt: 70.0,
                        w_pt: 300.0,
                        h_pt: 230.0,
                        chart: Some(PptChartData {
                            chart_type: "bar_percent".into(),
                            title: "Cơ cấu 100%".into(),
                            categories: vec!["Q1".into(), "Q2".into()],
                            series: vec![
                                PptChartSeries {
                                    name: "Online".into(),
                                    values: vec![60.0, 75.0],
                                    color: "#0F766E".into(),
                                    smooth: false,
                                    ..Default::default()
                                },
                                PptChartSeries {
                                    name: "Offline".into(),
                                    values: vec![40.0, 25.0],
                                    color: "#D97706".into(),
                                    smooth: false,
                                    ..Default::default()
                                },
                            ],
                            show_data_labels: false,
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                    PptElement {
                        id: "ch_sc".into(),
                        kind: "chart".into(),
                        x_pt: 640.0,
                        y_pt: 70.0,
                        w_pt: 300.0,
                        h_pt: 230.0,
                        chart: Some(PptChartData {
                            chart_type: "scatter".into(),
                            title: "Tương quan XY".into(),
                            categories: vec!["10".into(), "20".into(), "30".into(), "40".into()],
                            series: vec![PptChartSeries {
                                name: "Hiệu suất".into(),
                                values: vec![12.5, 28.0, 41.5, 63.0],
                                color: "#7C3AED".into(),
                                smooth: false,
                                ..Default::default()
                            }],
                            show_data_labels: true,
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let ppxml = read_zip_text(&mut archive, "ppt/presProps.xml").unwrap();
        let cxml = read_zip_text(&mut archive, "docProps/core.xml").unwrap();
        assert!(ppxml.contains(r#"loop="1""#));
        assert!(cxml.contains("<cp:category>Executive Deck</cp:category>"));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert!(back.slideshow_loop);
        assert_eq!(back.doc_category, "Executive Deck");
        assert_eq!(
            back.slides[0].elements[0]
                .chart
                .as_ref()
                .unwrap()
                .chart_type,
            "bar_stacked"
        );
        assert_eq!(
            back.slides[0].elements[1]
                .chart
                .as_ref()
                .unwrap()
                .chart_type,
            "bar_percent"
        );
        let sc = back.slides[0].elements[2].chart.as_ref().unwrap();
        assert_eq!(sc.chart_type, "scatter");
        assert_eq!(sc.categories, vec!["10", "20", "30", "40"]);
        assert_eq!(sc.series[0].values, vec![12.5, 28.0, 41.5, 63.0]);
    }

    #[test]
    fn r22_radar_barh_stacked_legend_glow_first_slide_and_advclick_roundtrip() {
        let deck = PptDeckModel {
            first_slide_num: 5,
            slides: vec![PptSlide {
                transition: "fade".into(),
                advance_after_ms: 4000,
                disable_advance_on_click: true,
                elements: vec![
                    PptElement {
                        id: "gl1".into(),
                        kind: "roundRect".into(),
                        x_pt: 40.0,
                        y_pt: 24.0,
                        w_pt: 320.0,
                        h_pt: 54.0,
                        text: "Glowing KPI Banner".into(),
                        fill_color: "#185ABD".into(),
                        text_color: "#FFFFFF".into(),
                        glow_color: "#38BDF8".into(),
                        glow_radius_pt: 8.0,
                        ..Default::default()
                    },
                    PptElement {
                        id: "ch_rad".into(),
                        kind: "chart".into(),
                        x_pt: 40.0,
                        y_pt: 100.0,
                        w_pt: 290.0,
                        h_pt: 230.0,
                        chart: Some(PptChartData {
                            chart_type: "radar".into(),
                            title: "Năng lực sản phẩm".into(),
                            categories: vec![
                                "Tốc độ".into(),
                                "An toàn".into(),
                                "UX".into(),
                                "Chuẩn".into(),
                            ],
                            series: vec![PptChartSeries {
                                name: "HMS".into(),
                                values: vec![92.0, 96.0, 90.0, 94.0],
                                color: "#185ABD".into(),
                                smooth: false,
                                ..Default::default()
                            }],
                            show_data_labels: true,
                            legend_pos: "t".into(),
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                    PptElement {
                        id: "ch_bhs".into(),
                        kind: "chart".into(),
                        x_pt: 350.0,
                        y_pt: 100.0,
                        w_pt: 290.0,
                        h_pt: 230.0,
                        chart: Some(PptChartData {
                            chart_type: "bar_h_stacked".into(),
                            title: "Thanh ngang xếp chồng".into(),
                            categories: vec!["Team A".into(), "Team B".into()],
                            series: vec![
                                PptChartSeries {
                                    name: "Xong".into(),
                                    values: vec![65.0, 80.0],
                                    color: "#0F766E".into(),
                                    smooth: false,
                                    ..Default::default()
                                },
                                PptChartSeries {
                                    name: "Đang làm".into(),
                                    values: vec![35.0, 20.0],
                                    color: "#D97706".into(),
                                    smooth: false,
                                    ..Default::default()
                                },
                            ],
                            show_data_labels: false,
                            legend_pos: "r".into(),
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                    PptElement {
                        id: "ch_bhp".into(),
                        kind: "chart".into(),
                        x_pt: 650.0,
                        y_pt: 100.0,
                        w_pt: 290.0,
                        h_pt: 230.0,
                        chart: Some(PptChartData {
                            chart_type: "bar_h_percent".into(),
                            title: "Thanh ngang 100%".into(),
                            categories: vec!["Q1".into(), "Q2".into()],
                            series: vec![
                                PptChartSeries {
                                    name: "B2B".into(),
                                    values: vec![70.0, 60.0],
                                    color: "#185ABD".into(),
                                    smooth: false,
                                    ..Default::default()
                                },
                                PptChartSeries {
                                    name: "B2C".into(),
                                    values: vec![30.0, 40.0],
                                    color: "#C43E1C".into(),
                                    smooth: false,
                                    ..Default::default()
                                },
                            ],
                            show_data_labels: false,
                            legend_pos: "none".into(),
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let pxml = read_zip_text(&mut archive, "ppt/presentation.xml").unwrap();
        let sxml = read_zip_text(&mut archive, "ppt/slides/slide1.xml").unwrap();
        assert!(pxml.contains(r#"firstSlideNum="5""#));
        assert!(sxml.contains(r#"advClick="0""#));
        assert!(sxml.contains(r#"<a:glow rad="101600">"#));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.first_slide_num, 5);
        assert!(back.slides[0].disable_advance_on_click);
        assert_eq!(back.slides[0].advance_after_ms, 4000);
        assert!((back.slides[0].elements[0].glow_radius_pt - 8.0).abs() < 0.2);
        assert_eq!(
            back.slides[0].elements[0].glow_color.to_uppercase(),
            "#38BDF8"
        );
        let ch_rad = back.slides[0].elements[1].chart.as_ref().unwrap();
        assert_eq!(ch_rad.chart_type, "radar");
        assert_eq!(ch_rad.legend_pos, "t");
        let ch_bhs = back.slides[0].elements[2].chart.as_ref().unwrap();
        assert_eq!(ch_bhs.chart_type, "bar_h_stacked");
        assert_eq!(ch_bhs.legend_pos, "r");
        let ch_bhp = back.slides[0].elements[3].chart.as_ref().unwrap();
        assert_eq!(ch_bhp.chart_type, "bar_h_percent");
        assert_eq!(ch_bhp.legend_pos, "none");
    }

    #[test]
    fn r23_soft_edge_reflection_area_stacked_line_markers_axis_titles_and_custom_shows_roundtrip() {
        let deck = PptDeckModel {
            show_without_animation: true,
            custom_shows: vec![PptCustomShow {
                name: "Executive Summary".into(),
                slide_indices: vec![0, 1],
            }],
            slides: vec![
                PptSlide {
                    elements: vec![
                        PptElement {
                            id: "se1".into(),
                            kind: "roundRect".into(),
                            x_pt: 50.0,
                            y_pt: 50.0,
                            w_pt: 240.0,
                            h_pt: 100.0,
                            text: "Soft Edge + Reflection".into(),
                            fill_color: "#185ABD".into(),
                            text_color: "#FFFFFF".into(),
                            glow_color: "#38BDF8".into(),
                            glow_radius_pt: 6.0,
                            shadow: true,
                            reflection: true,
                            soft_edge_pt: 5.0,
                            ..Default::default()
                        },
                        PptElement {
                            id: "ch_as".into(),
                            kind: "chart".into(),
                            x_pt: 320.0,
                            y_pt: 40.0,
                            w_pt: 300.0,
                            h_pt: 200.0,
                            chart: Some(PptChartData {
                                chart_type: "area_stacked".into(),
                                title: "Stacked Area".into(),
                                categories: vec!["Q1".into(), "Q2".into(), "Q3".into()],
                                series: vec![
                                    PptChartSeries {
                                        name: "Core".into(),
                                        values: vec![10.0, 18.0, 26.0],
                                        color: "#185ABD".into(),
                                        smooth: false,
                                        ..Default::default()
                                    },
                                    PptChartSeries {
                                        name: "Cloud".into(),
                                        values: vec![8.0, 14.0, 22.0],
                                        color: "#107C41".into(),
                                        smooth: false,
                                        ..Default::default()
                                    },
                                ],
                                show_data_labels: false,
                                legend_pos: "b".into(),
                                cat_axis_title: "Quarters".into(),
                                val_axis_title: "Revenue (M)".into(),
                                ..Default::default()
                            }),
                            ..Default::default()
                        },
                        PptElement {
                            id: "ch_lm".into(),
                            kind: "chart".into(),
                            x_pt: 320.0,
                            y_pt: 260.0,
                            w_pt: 300.0,
                            h_pt: 200.0,
                            chart: Some(PptChartData {
                                chart_type: "line_markers".into(),
                                title: "Trend Markers".into(),
                                categories: vec!["T1".into(), "T2".into(), "T3".into()],
                                series: vec![PptChartSeries {
                                    name: "NPS".into(),
                                    values: vec![62.0, 74.0, 81.0],
                                    color: "#C43E1C".into(),
                                    smooth: false,
                                    ..Default::default()
                                }],
                                show_data_labels: true,
                                legend_pos: "t".into(),
                                cat_axis_title: "Month".into(),
                                val_axis_title: "Score".into(),
                                ..Default::default()
                            }),
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                },
                PptSlide {
                    elements: vec![PptElement {
                        id: "ch_ap".into(),
                        kind: "chart".into(),
                        x_pt: 60.0,
                        y_pt: 60.0,
                        w_pt: 360.0,
                        h_pt: 240.0,
                        chart: Some(PptChartData {
                            chart_type: "area_percent".into(),
                            title: "Share %".into(),
                            categories: vec!["2025".into(), "2026".into()],
                            series: vec![
                                PptChartSeries {
                                    name: "A".into(),
                                    values: vec![60.0, 55.0],
                                    color: "#185ABD".into(),
                                    smooth: false,
                                    ..Default::default()
                                },
                                PptChartSeries {
                                    name: "B".into(),
                                    values: vec![40.0, 45.0],
                                    color: "#C43E1C".into(),
                                    smooth: false,
                                    ..Default::default()
                                },
                            ],
                            show_data_labels: false,
                            legend_pos: "r".into(),
                            cat_axis_title: "Year".into(),
                            val_axis_title: "Percent".into(),
                            ..Default::default()
                        }),
                        ..Default::default()
                    }],
                    ..Default::default()
                },
            ],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let pxml = read_zip_text(&mut archive, "ppt/presentation.xml").unwrap();
        let ppxml = read_zip_text(&mut archive, "ppt/presProps.xml").unwrap();
        let s1xml = read_zip_text(&mut archive, "ppt/slides/slide1.xml").unwrap();
        assert!(pxml.contains(r#"<p:custShow name="Executive Summary" id="0">"#));
        assert!(ppxml.contains(r#"showAnimation="0""#));
        let idx_glow = s1xml.find("<a:glow ").unwrap();
        let idx_shdw = s1xml.find("<a:outerShdw ").unwrap();
        let idx_refl = s1xml.find("<a:reflection ").unwrap();
        let idx_soft = s1xml.find("<a:softEdge ").unwrap();
        assert!(idx_glow < idx_shdw && idx_shdw < idx_refl && idx_refl < idx_soft);

        let back = read_pptx_bytes(&bytes).unwrap();
        assert!(back.show_without_animation);
        assert_eq!(back.custom_shows.len(), 1);
        assert_eq!(back.custom_shows[0].name, "Executive Summary");
        assert_eq!(back.custom_shows[0].slide_indices, vec![0, 1]);
        assert!(back.slides[0].elements[0].reflection);
        assert!((back.slides[0].elements[0].soft_edge_pt - 5.0).abs() < 0.2);
        let ch_as = back.slides[0].elements[1].chart.as_ref().unwrap();
        assert_eq!(ch_as.chart_type, "area_stacked");
        assert_eq!(ch_as.cat_axis_title, "Quarters");
        assert_eq!(ch_as.val_axis_title, "Revenue (M)");
        let ch_lm = back.slides[0].elements[2].chart.as_ref().unwrap();
        assert_eq!(ch_lm.chart_type, "line_markers");
        assert_eq!(ch_lm.cat_axis_title, "Month");
        assert_eq!(ch_lm.val_axis_title, "Score");
        let ch_ap = back.slides[1].elements[0].chart.as_ref().unwrap();
        assert_eq!(ch_ap.chart_type, "area_percent");
        assert_eq!(ch_ap.cat_axis_title, "Year");
        assert_eq!(ch_ap.val_axis_title, "Percent");
    }

    #[test]
    fn r24_bevel_autofit_vertical_text_and_chart_trendline_dtable_minor_gridlines_roundtrip() {
        let deck = PptDeckModel {
            doc_title: "Deck R24".into(),
            slides: vec![PptSlide {
                elements: vec![
                    PptElement {
                        id: "sh_3d".into(),
                        kind: "rect".into(),
                        x_pt: 50.0,
                        y_pt: 50.0,
                        w_pt: 180.0,
                        h_pt: 160.0,
                        text: "3D Vertical AutoFit".into(),
                        fill_color: "#185ABD".into(),
                        text_color: "#FFFFFF".into(),
                        bevel_preset: "relaxedInset".into(),
                        bevel_width_pt: 6.0,
                        bevel_height_pt: 3.0,
                        text_autofit: "shrink".into(),
                        text_vertical: "vert270".into(),
                        ..Default::default()
                    },
                    PptElement {
                        id: "ch_r24".into(),
                        kind: "chart".into(),
                        x_pt: 260.0,
                        y_pt: 50.0,
                        w_pt: 400.0,
                        h_pt: 280.0,
                        chart: Some(PptChartData {
                            chart_type: "bar".into(),
                            title: "Growth Trend".into(),
                            categories: vec!["Q1".into(), "Q2".into(), "Q3".into(), "Q4".into()],
                            series: vec![PptChartSeries {
                                name: "Revenue".into(),
                                values: vec![100.0, 140.0, 175.0, 220.0],
                                color: "#185ABD".into(),
                                smooth: false,
                                ..Default::default()
                            }],
                            trendline_type: "linear".into(),
                            show_data_table: true,
                            minor_gridlines: true,
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        let c1 = read_zip_text(&mut zf, "ppt/charts/chart1.xml").unwrap();
        assert!(s1.contains(r#"<a:bevelT w="76200" h="38100" prst="relaxedInset"/>"#));
        assert!(s1.contains(r#"vert="vert270""#));
        assert!(s1.contains("<a:normAutofit/>"));
        assert!(c1.contains(r#"<c:trendline><c:trendlineType val="linear"/>"#));
        assert!(c1.contains("<c:dTable>"));
        assert!(c1.contains("<c:minorGridlines/>"));

        let back = read_pptx_bytes(&bytes).unwrap();
        let el = &back.slides[0].elements[0];
        assert_eq!(el.bevel_preset, "relaxedInset");
        assert!((el.bevel_width_pt - 6.0).abs() < 0.2);
        assert!((el.bevel_height_pt - 3.0).abs() < 0.2);
        assert_eq!(el.text_autofit, "shrink");
        assert_eq!(el.text_vertical, "vert270");
        let ch = back.slides[0].elements[1].chart.as_ref().unwrap();
        assert_eq!(ch.trendline_type, "linear");
        assert!(ch.show_data_table);
        assert!(ch.minor_gridlines);
    }

    #[test]
    fn r25_ppt16_embedded_chart_xlsx_gap_overlap_hover_action_and_notes_master_roundtrip() {
        let deck = PptDeckModel {
            doc_title: "PPT16 R25".into(),
            slides: vec![
                PptSlide {
                    notes: "Speaker note requiring NotesMaster".into(),
                    elements: vec![
                        PptElement {
                            id: "el_hover1".into(),
                            kind: "roundRect".into(),
                            x_pt: 40.0,
                            y_pt: 30.0,
                            w_pt: 200.0,
                            h_pt: 50.0,
                            text: "Hover Next".into(),
                            hover_action: "nextslide".into(),
                            ..Default::default()
                        },
                        PptElement {
                            id: "el_hover2".into(),
                            kind: "roundRect".into(),
                            x_pt: 260.0,
                            y_pt: 30.0,
                            w_pt: 200.0,
                            h_pt: 50.0,
                            text: "Hover URL".into(),
                            hover_action: "https://hms.pro.vn".into(),
                            hover_tooltip: "Open HMS Portal".into(),
                            ..Default::default()
                        },
                        PptElement {
                            id: "el_ch".into(),
                            kind: "chart".into(),
                            x_pt: 40.0,
                            y_pt: 100.0,
                            w_pt: 420.0,
                            h_pt: 250.0,
                            chart: Some(PptChartData {
                                chart_type: "bar".into(),
                                title: "Revenue".into(),
                                categories: vec!["Q1".into(), "Q2".into()],
                                series: vec![
                                    PptChartSeries {
                                        name: "Actual".into(),
                                        values: vec![120.0, 180.0],
                                        color: "#C43E1C".into(),
                                        smooth: false,
                                        ..Default::default()
                                    },
                                    PptChartSeries {
                                        name: "Target".into(),
                                        values: vec![110.0, 170.0],
                                        color: "#2B579A".into(),
                                        smooth: false,
                                        ..Default::default()
                                    },
                                ],
                                gap_width: 80,
                                overlap: Some(25),
                                ..Default::default()
                            }),
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                },
                PptSlide {
                    elements: vec![PptElement {
                        id: "s2_t".into(),
                        kind: "textbox".into(),
                        text: "Slide 2".into(),
                        ..Default::default()
                    }],
                    ..Default::default()
                },
            ],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        assert!(zf.by_name("ppt/charts/_rels/chart1.xml.rels").is_ok());
        assert!(zf
            .by_name("ppt/embeddings/Microsoft_Excel_Worksheet.xlsx")
            .is_ok());
        assert!(zf.by_name("ppt/notesMasters/notesMaster1.xml").is_ok());
        assert!(zf
            .by_name("ppt/notesMasters/_rels/notesMaster1.xml.rels")
            .is_ok());
        assert!(zf.by_name("ppt/theme/theme2.xml").is_ok());
        let nm_rels =
            read_zip_text(&mut zf, "ppt/notesMasters/_rels/notesMaster1.xml.rels").unwrap();
        assert!(nm_rels.contains("../theme/theme2.xml"));
        let c1 = read_zip_text(&mut zf, "ppt/charts/chart1.xml").unwrap();
        assert!(c1.contains(r#"<c:gapWidth val="80"/>"#));
        assert!(c1.contains(r#"<c:overlap val="25"/>"#));
        assert!(c1.contains(r#"<c:externalData r:id="rId3">"#));
        let pxml = read_zip_text(&mut zf, "ppt/presentation.xml").unwrap();
        assert!(pxml.contains("<p:notesMasterIdLst>"));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.slides[0].elements[0].hover_action, "nextslide");
        assert_eq!(
            back.slides[0].elements[1].hover_action,
            "https://hms.pro.vn"
        );
        assert_eq!(back.slides[0].elements[1].hover_tooltip, "Open HMS Portal");
        let ch = back.slides[0].elements[2].chart.as_ref().unwrap();
        assert_eq!(ch.gap_width, 80);
        assert_eq!(ch.overlap, Some(25));
    }

    #[test]
    fn r26_ppt16_axis_scale_numfmt_pie_explosion_exact_emb_names_and_handout_master_roundtrip() {
        let deck = PptDeckModel {
            doc_title: "PPT16 R26".into(),
            handout_header: "HMS-ESHOW Handout Header".into(),
            handout_footer: "HMS-ESHOW Handout Footer".into(),
            slides: vec![PptSlide {
                notes: "Slide notes with both NotesMaster and HandoutMaster".into(),
                elements: vec![
                    PptElement {
                        id: "ch1".into(),
                        kind: "chart".into(),
                        x_pt: 40.0,
                        y_pt: 40.0,
                        w_pt: 420.0,
                        h_pt: 260.0,
                        chart: Some(PptChartData {
                            chart_type: "bar".into(),
                            title: "Scaled Revenue".into(),
                            categories: vec!["Q1".into(), "Q2".into()],
                            series: vec![PptChartSeries {
                                name: "Actual".into(),
                                values: vec![120.0, 240.0],
                                color: "#C43E1C".into(),
                                smooth: false,
                                ..Default::default()
                            }],
                            val_min: Some(0.0),
                            val_max: Some(300.0),
                            val_major_unit: Some(50.0),
                            val_num_fmt: "#,##0".into(),
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                    PptElement {
                        id: "ch2".into(),
                        kind: "chart".into(),
                        x_pt: 480.0,
                        y_pt: 40.0,
                        w_pt: 400.0,
                        h_pt: 260.0,
                        chart: Some(PptChartData {
                            chart_type: "pie".into(),
                            title: "Mix".into(),
                            categories: vec!["Pro".into(), "Team".into()],
                            series: vec![PptChartSeries {
                                name: "Share".into(),
                                values: vec![65.0, 35.0],
                                color: "#2B579A".into(),
                                smooth: false,
                                ..Default::default()
                            }],
                            pie_explosion: 18,
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        assert!(zf
            .by_name("ppt/embeddings/Microsoft_Excel_Worksheet.xlsx")
            .is_ok());
        assert!(zf
            .by_name("ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx")
            .is_ok());
        assert!(zf.by_name("ppt/handoutMasters/handoutMaster1.xml").is_ok());
        assert!(zf.by_name("ppt/theme/theme2.xml").is_ok());
        assert!(zf.by_name("ppt/theme/theme3.xml").is_ok());
        let hm_rels =
            read_zip_text(&mut zf, "ppt/handoutMasters/_rels/handoutMaster1.xml.rels").unwrap();
        assert!(hm_rels.contains("../theme/theme3.xml"));
        let c1 = read_zip_text(&mut zf, "ppt/charts/chart1.xml").unwrap();
        assert!(c1.contains(r#"<c:max val="300"/>"#));
        assert!(c1.contains(r#"<c:min val="0"/>"#));
        assert!(c1.contains(r#"<c:majorUnit val="50"/>"#));
        assert!(c1.contains(r##"<c:numFmt formatCode="#,##0" sourceLinked="0"/>"##));
        let c2 = read_zip_text(&mut zf, "ppt/charts/chart2.xml").unwrap();
        assert!(c2.contains(r#"<c:explosion val="18"/>"#));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.handout_header, "HMS-ESHOW Handout Header");
        assert_eq!(back.handout_footer, "HMS-ESHOW Handout Footer");
        let bc1 = back.slides[0].elements[0].chart.as_ref().unwrap();
        assert_eq!(bc1.val_min, Some(0.0));
        assert_eq!(bc1.val_max, Some(300.0));
        assert_eq!(bc1.val_major_unit, Some(50.0));
        assert_eq!(bc1.val_num_fmt, "#,##0");
        let bc2 = back.slides[0].elements[1].chart.as_ref().unwrap();
        assert_eq!(bc2.pie_explosion, 18);
    }

    #[test]
    fn r27_chart_companion_parts_custom_props_log_reverse_blanks_and_error_bars_roundtrip() {
        let mut cprops = HashMap::new();
        cprops.insert("Department".into(), "HMS Engineering".into());
        cprops.insert("Revision".into(), "27".into());
        let deck = PptDeckModel {
            doc_title: "R27 Scientific Chart".into(),
            custom_props: cprops,
            slides: vec![PptSlide {
                elements: vec![PptElement {
                    id: "c1".into(),
                    kind: "chart".into(),
                    x_pt: 40.0,
                    y_pt: 40.0,
                    w_pt: 520.0,
                    h_pt: 320.0,
                    chart: Some(PptChartData {
                        chart_type: "line".into(),
                        title: "Log Signal Response".into(),
                        categories: vec!["T1".into(), "T2".into(), "T3".into(), "T4".into()],
                        series: vec![PptChartSeries {
                            name: "Signal".into(),
                            values: vec![10.0, 100.0, 1000.0, 10000.0],
                            color: "#185ABD".into(),
                            smooth: false,
                            ..Default::default()
                        }],
                        val_log_base: Some(10.0),
                        val_reverse_order: true,
                        disp_blanks_as: "span".into(),
                        err_bar_type: "both".into(),
                        err_bar_val_type: "percentage".into(),
                        err_bar_val: 10.0,
                        ..Default::default()
                    }),
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        assert!(zf.by_name("docProps/custom.xml").is_ok());
        assert!(zf.by_name("ppt/charts/style1.xml").is_ok());
        assert!(zf.by_name("ppt/charts/colors1.xml").is_ok());
        let c1 = read_zip_text(&mut zf, "ppt/charts/chart1.xml").unwrap();
        assert!(c1.contains(r#"<c:logBase val="10"/>"#));
        assert!(c1.contains(r#"<c:orientation val="maxMin"/>"#));
        assert!(c1.contains(r#"<c:dispBlanksAs val="span"/>"#));
        assert!(c1.contains(r#"<c:errBarType val="both"/>"#));
        assert!(c1.contains(r#"<c:errValType val="percentage"/>"#));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(
            back.custom_props.get("Department").map(String::as_str),
            Some("HMS Engineering")
        );
        assert_eq!(
            back.custom_props.get("Revision").map(String::as_str),
            Some("27")
        );
        let ch = back.slides[0].elements[0].chart.as_ref().unwrap();
        assert_eq!(ch.val_log_base, Some(10.0));
        assert!(ch.val_reverse_order);
        assert_eq!(ch.disp_blanks_as, "span");
        assert_eq!(ch.err_bar_type, "both");
        assert_eq!(ch.err_bar_val_type, "percentage");
        assert!((ch.err_bar_val - 10.0).abs() < 1e-6);
    }

    #[test]
    fn r28_ppt16_pres_props_kiosk_range_pen_and_smooth_series_roundtrip() {
        let deck = PptDeckModel {
            slideshow_type: "kiosk".into(),
            slideshow_kiosk_restart_ms: 420_000,
            slideshow_loop: true,
            slideshow_manual_advance: true,
            slideshow_no_narration: true,
            slideshow_range_start: 1,
            slideshow_range_end: 2,
            slideshow_pen_color: "#185ABD".into(),
            slides: vec![
                PptSlide {
                    elements: vec![PptElement {
                        id: "c1".into(),
                        kind: "chart".into(),
                        x_pt: 40.0,
                        y_pt: 40.0,
                        w_pt: 520.0,
                        h_pt: 320.0,
                        chart: Some(PptChartData {
                            chart_type: "line_markers".into(),
                            title: "Smooth Trend".into(),
                            categories: vec!["Q1".into(), "Q2".into(), "Q3".into(), "Q4".into()],
                            series: vec![PptChartSeries {
                                name: "Gain".into(),
                                values: vec![12.0, 48.0, 31.0, 74.0],
                                color: "#185ABD".into(),
                                smooth: true,
                                ..Default::default()
                            }],
                            ..Default::default()
                        }),
                        ..Default::default()
                    }],
                    ..Default::default()
                },
                PptSlide::default(),
                PptSlide::default(),
            ],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let ppxml = read_zip_text(&mut zf, "ppt/presProps.xml").unwrap();
        assert!(ppxml.contains(r#"<p:kiosk restart="420000"/>"#));
        assert!(ppxml.contains(r#"useTimings="0""#));
        assert!(ppxml.contains(r#"showNarration="0""#));
        assert!(ppxml.contains(r#"<p:sldRg st="1" end="2"/>"#));
        assert!(ppxml.contains(r#"<p:penClr><a:srgbClr val="185ABD"/></p:penClr>"#));
        let c1 = read_zip_text(&mut zf, "ppt/charts/chart1.xml").unwrap();
        assert!(c1.contains(r#"<c:smooth val="1"/>"#));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.slideshow_type, "kiosk");
        assert_eq!(back.slideshow_kiosk_restart_ms, 420_000);
        assert!(back.slideshow_loop);
        assert!(back.slideshow_manual_advance);
        assert!(back.slideshow_no_narration);
        assert_eq!(back.slideshow_range_start, 1);
        assert_eq!(back.slideshow_range_end, 2);
        assert_eq!(back.slideshow_pen_color, "#185ABD");
        let ch = back.slides[0].elements[0].chart.as_ref().unwrap();
        assert!(ch.series[0].smooth);
    }

    #[test]
    fn r29_ppt16_view_props_text_warp_picture_crop_and_pattern_bg_roundtrip() {
        let mut media = HashMap::new();
        media.insert(
            "image1.png".to_string(),
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==".to_string(),
        );
        let deck = PptDeckModel {
            view_last_view: "sldView".into(),
            view_zoom_pct: 80,
            grid_spacing_pt: 12.0,
            media,
            slides: vec![PptSlide {
                bg_pattern: "dnDiag".into(),
                bg_pattern_fg: "#185ABD".into(),
                bg_pattern_bg: "#EFF6FF".into(),
                elements: vec![
                    PptElement {
                        id: "w1".into(),
                        kind: "textbox".into(),
                        x_pt: 60.0,
                        y_pt: 40.0,
                        w_pt: 440.0,
                        h_pt: 84.0,
                        text: "HMS R29 WordArt Arch".into(),
                        text_warp: "textArchUp".into(),
                        ..Default::default()
                    },
                    PptElement {
                        id: "p1".into(),
                        kind: "image".into(),
                        x_pt: 120.0,
                        y_pt: 160.0,
                        w_pt: 320.0,
                        h_pt: 180.0,
                        image_name: "image1.png".into(),
                        lock_aspect_ratio: true,
                        crop_left: 0.15,
                        crop_top: 0.10,
                        crop_right: 0.15,
                        crop_bottom: 0.10,
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let vpxml = read_zip_text(&mut zf, "ppt/viewProps.xml").unwrap();
        assert!(vpxml.contains(r#"lastView="sldView""#));
        assert!(vpxml.contains(r#"<a:sx n="80" d="100"/>"#));
        assert!(vpxml.contains(r#"cx="152400""#));
        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        assert!(s1.contains(r#"<a:pattFill prst="dnDiag"><a:fgClr><a:srgbClr val="185ABD"/></a:fgClr><a:bgClr><a:srgbClr val="EFF6FF"/></a:bgClr></a:pattFill>"#));
        assert!(s1.contains(r#"<a:prstTxWarp prst="textArchUp"><a:avLst/></a:prstTxWarp>"#));
        assert!(s1.contains(r#"<a:picLocks noChangeAspect="1"/>"#));
        assert!(s1.contains(r#"<a:srcRect l="15000" t="10000" r="15000" b="10000"/>"#));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.view_last_view, "sldView");
        assert_eq!(back.view_zoom_pct, 80);
        assert!((back.grid_spacing_pt - 12.0).abs() < 0.05);
        let sl = &back.slides[0];
        assert_eq!(sl.bg_pattern, "dnDiag");
        assert_eq!(sl.bg_pattern_fg, "#185ABD");
        assert_eq!(sl.bg_pattern_bg, "#EFF6FF");
        assert_eq!(sl.elements[0].text_warp, "textArchUp");
        assert!(sl.elements[1].lock_aspect_ratio);
        assert!((sl.elements[1].crop_left - 0.15).abs() < 1e-4);
        assert!((sl.elements[1].crop_top - 0.10).abs() < 1e-4);
        assert!((sl.elements[1].crop_right - 0.15).abs() < 1e-4);
        assert!((sl.elements[1].crop_bottom - 0.10).abs() < 1e-4);
    }

    #[test]
    fn r30_ppt16_image_color_effects_compound_line_bullet_style_and_view_comments_roundtrip() {
        let mut media = HashMap::new();
        media.insert(
            "image1.png".to_string(),
            B64.encode(b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR"),
        );
        let deck = PptDeckModel {
            view_show_comments: Some(false),
            media,
            slides: vec![PptSlide {
                elements: vec![
                    PptElement {
                        id: "el1".into(),
                        kind: "roundRect".into(),
                        x_pt: 60.0,
                        y_pt: 50.0,
                        w_pt: 420.0,
                        h_pt: 120.0,
                        text: "Bullet Alpha\nBullet Beta".into(),
                        list_kind: "bullet".into(),
                        bullet_color: "#C43E1C".into(),
                        bullet_size_pct: 135,
                        fill_color: "#FFFFFF".into(),
                        stroke_color: "#185ABD".into(),
                        stroke_pt: 4.5,
                        stroke_compound: "dbl".into(),
                        stroke_cap: "rnd".into(),
                        ..Default::default()
                    },
                    PptElement {
                        id: "img2".into(),
                        kind: "image".into(),
                        x_pt: 520.0,
                        y_pt: 60.0,
                        w_pt: 240.0,
                        h_pt: 150.0,
                        image_name: "image1.png".into(),
                        img_grayscale: true,
                        img_bilevel_thresh: 50,
                        img_brightness_pct: 20,
                        img_contrast_pct: 16,
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let vpxml = read_zip_text(&mut zf, "ppt/viewProps.xml").unwrap();
        assert!(vpxml.contains(r#"showComments="0""#));
        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        assert!(s1.contains(r#"<a:ln w="57150" cap="rnd" cmpd="dbl">"#));
        assert!(
            s1.contains(r#"<a:buClr><a:srgbClr val="C43E1C"/></a:buClr><a:buSzPct val="135000"/>"#)
        );
        assert!(s1.contains(
            r#"<a:biLevel thresh="50000"/><a:grayscl/><a:lum bright="20000" contrast="16000"/>"#
        ));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.view_show_comments, Some(false));
        let sl = &back.slides[0];
        assert_eq!(sl.elements[0].stroke_compound, "dbl");
        assert_eq!(sl.elements[0].stroke_cap, "rnd");
        assert!((sl.elements[0].stroke_pt - 4.5).abs() < 0.05);
        assert_eq!(sl.elements[0].bullet_color, "#C43E1C");
        assert_eq!(sl.elements[0].bullet_size_pct, 135);
        assert!(sl.elements[1].img_grayscale);
        assert_eq!(sl.elements[1].img_bilevel_thresh, 50);
        assert_eq!(sl.elements[1].img_brightness_pct, 20);
        assert_eq!(sl.elements[1].img_contrast_pct, 16);
    }

    #[test]
    fn r31_ppt16_shape_pattern_inner_shadow_line_join_transparent_pic_rtl_and_master_shapes_roundtrip(
    ) {
        let mut media = HashMap::new();
        media.insert(
            "chroma.png".to_string(),
            B64.encode(b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR"),
        );
        let deck = PptDeckModel {
            save_subset_fonts: true,
            embed_truetype_fonts: true,
            auto_compress_pictures: Some(false),
            media,
            slides: vec![PptSlide {
                hide_master_shapes: true,
                elements: vec![
                    PptElement {
                        id: "el1".into(),
                        kind: "roundRect".into(),
                        x_pt: 60.0,
                        y_pt: 50.0,
                        w_pt: 380.0,
                        h_pt: 140.0,
                        text: "HMS R31 Pattern & RTL".into(),
                        align: "center".into(),
                        rtl: true,
                        fill_pattern: "wdDnDiag".into(),
                        fill_pattern_fg: "#185ABD".into(),
                        fill_pattern_bg: "#EFF6FF".into(),
                        stroke_color: "#C43E1C".into(),
                        stroke_pt: 3.0,
                        stroke_join: "bevel".into(),
                        inner_shadow: true,
                        ..Default::default()
                    },
                    PptElement {
                        id: "img2".into(),
                        kind: "image".into(),
                        x_pt: 480.0,
                        y_pt: 60.0,
                        w_pt: 220.0,
                        h_pt: 140.0,
                        image_name: "chroma.png".into(),
                        img_transparent_color: "#FFFFFF".into(),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let pxml = read_zip_text(&mut zf, "ppt/presentation.xml").unwrap();
        assert!(pxml.contains(r#"embedTrueTypeFonts="1""#));
        assert!(pxml.contains(r#"saveSubsetFonts="1""#));
        assert!(pxml.contains(r#"autoCompressPictures="0""#));
        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        assert!(s1.contains(r#"showMasterSp="0""#));
        assert!(s1.contains(r#"<a:pattFill prst="wdDnDiag"><a:fgClr><a:srgbClr val="185ABD"/></a:fgClr><a:bgClr><a:srgbClr val="EFF6FF"/></a:bgClr></a:pattFill>"#));
        assert!(s1.contains("<a:bevel/>"));
        assert!(s1.contains("<a:innerShdw "));
        assert!(s1.contains(r#"rtl="1""#));
        assert!(s1.contains(r#"<a:clrChange><a:clrFrom><a:srgbClr val="FFFFFF"/></a:clrFrom><a:clrTo><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange>"#));

        let back = read_pptx_bytes(&bytes).unwrap();
        assert!(back.save_subset_fonts);
        assert!(back.embed_truetype_fonts);
        assert_eq!(back.auto_compress_pictures, Some(false));
        let sl = &back.slides[0];
        assert!(sl.hide_master_shapes);
        assert_eq!(sl.elements[0].fill_pattern, "wdDnDiag");
        assert_eq!(sl.elements[0].fill_pattern_fg, "#185ABD");
        assert_eq!(sl.elements[0].fill_pattern_bg, "#EFF6FF");
        assert_eq!(sl.elements[0].stroke_join, "bevel");
        assert!(sl.elements[0].inner_shadow);
        assert!(sl.elements[0].rtl);
        assert_eq!(sl.elements[1].img_transparent_color, "#FFFFFF");
    }

    #[test]
    fn r32_ppt16_highlight_baseline_smallcaps_dblstrike_nowrap_tabs_pic_border_shadow_and_rtl_deck_roundtrip(
    ) {
        let mut media = HashMap::new();
        media.insert(
            "photo_r32.png".to_string(),
            B64.encode(b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR"),
        );
        let deck = PptDeckModel {
            rtl: true,
            hide_special_placeholders_on_title: true,
            media,
            slides: vec![PptSlide {
                elements: vec![
                    PptElement {
                        id: "el1".into(),
                        kind: "roundRect".into(),
                        x_pt: 60.0,
                        y_pt: 50.0,
                        w_pt: 440.0,
                        h_pt: 130.0,
                        text: "HMS R32 Highlight\tSuperscript".into(),
                        align: "center".into(),
                        text_highlight: "#FFFF00".into(),
                        text_baseline_pct: 30,
                        small_caps: true,
                        double_strike: true,
                        underline_style: "dbl".into(),
                        text_no_wrap: true,
                        tab_stops: vec![PptTabStop {
                            pos_pt: 220.0,
                            align: "ctr".into(),
                        }],
                        ..Default::default()
                    },
                    PptElement {
                        id: "img2".into(),
                        kind: "image".into(),
                        x_pt: 520.0,
                        y_pt: 60.0,
                        w_pt: 180.0,
                        h_pt: 120.0,
                        image_name: "photo_r32.png".into(),
                        stroke_color: "#C43E1C".into(),
                        stroke_pt: 3.0,
                        shadow: true,
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let pxml = read_zip_text(&mut zf, "ppt/presentation.xml").unwrap();
        assert!(pxml.contains(r#"rtl="1""#), "pxml={pxml}");
        assert!(
            pxml.contains(r#"showSpecialPlsOnTitleSld="0""#),
            "pxml={pxml}"
        );

        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        assert!(s1.contains(r#"wrap="none""#), "s1={s1}");
        assert!(
            s1.contains(r#"<a:tabLst><a:tab pos="2794000" algn="ctr"/></a:tabLst>"#),
            "s1={s1}"
        );
        assert!(s1.contains(r#"u="dbl""#), "s1={s1}");
        assert!(s1.contains(r#"strike="dblStrike""#), "s1={s1}");
        assert!(s1.contains(r#"cap="small""#), "s1={s1}");
        assert!(s1.contains(r#"baseline="30000""#), "s1={s1}");
        assert!(
            s1.contains(r#"<a:highlight><a:srgbClr val="FFFF00"/></a:highlight>"#),
            "s1={s1}"
        );
        assert!(s1.contains(r#"<a:ln w="38100"><a:solidFill><a:srgbClr val="C43E1C"/></a:solidFill></a:ln><a:effectLst><a:outerShdw "#), "s1={s1}");

        let back = read_pptx_bytes(&bytes).unwrap();
        assert!(back.rtl);
        assert!(back.hide_special_placeholders_on_title);
        let sl = &back.slides[0];
        let e0 = &sl.elements[0];
        assert_eq!(e0.text_highlight, "#FFFF00");
        assert_eq!(e0.text_baseline_pct, 30);
        assert!(e0.small_caps);
        assert!(e0.double_strike);
        assert!(e0.strike);
        assert!(e0.underline);
        assert_eq!(e0.underline_style, "dbl");
        assert!(e0.text_no_wrap);
        assert_eq!(e0.tab_stops.len(), 1);
        assert!((e0.tab_stops[0].pos_pt - 220.0).abs() < 0.1);
        assert_eq!(e0.tab_stops[0].align, "ctr");

        let e1 = &sl.elements[1];
        assert_eq!(e1.kind, "image");
        assert_eq!(e1.stroke_color, "#C43E1C");
        assert!((e1.stroke_pt - 3.0).abs() < 0.1);
        assert!(e1.shadow);
    }

    #[test]
    fn r33_ppt16_remove_pii_text_outline_glow_indent_bullet_start_char_hidden_aspect_and_upright_roundtrip(
    ) {
        let deck = PptDeckModel {
            remove_personal_info_on_save: true,
            slides: vec![PptSlide {
                elements: vec![
                    PptElement {
                        id: "el1".into(),
                        kind: "roundRect".into(),
                        x_pt: 50.0,
                        y_pt: 50.0,
                        w_pt: 440.0,
                        h_pt: 140.0,
                        text: "HMS R33 Outline & Glow\nNumbered StartAt 5".into(),
                        align: "left".into(),
                        list_kind: "numbered".into(),
                        bullet_start_at: 5,
                        para_left_indent_pt: 42.0,
                        para_first_line_indent_pt: -24.0,
                        para_def_tab_sz_pt: 54.0,
                        text_outline_color: "#CC0000".into(),
                        text_outline_pt: 1.5,
                        text_glow_color: "#FFCC00".into(),
                        text_glow_radius_pt: 8.0,
                        lock_aspect_ratio: true,
                        text_upright: true,
                        ..Default::default()
                    },
                    PptElement {
                        id: "el2".into(),
                        kind: "rect".into(),
                        x_pt: 520.0,
                        y_pt: 50.0,
                        w_pt: 180.0,
                        h_pt: 90.0,
                        text: "Hidden Shape R33".into(),
                        hidden: true,
                        ..Default::default()
                    },
                    PptElement {
                        id: "el3".into(),
                        kind: "textbox".into(),
                        x_pt: 50.0,
                        y_pt: 220.0,
                        w_pt: 420.0,
                        h_pt: 100.0,
                        text: "Star Bullet Alpha\nStar Bullet Beta".into(),
                        list_kind: "bullet".into(),
                        bullet_char: "★".into(),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let pxml = read_zip_text(&mut zf, "ppt/presentation.xml").unwrap();
        assert!(
            pxml.contains(r#"removePersonalInfoOnSave="1""#),
            "pxml={pxml}"
        );

        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        assert!(s1.contains(r#"<a:spLocks noChangeAspect="1"/>"#), "s1={s1}");
        assert!(s1.contains(r#"hidden="1""#), "s1={s1}");
        assert!(s1.contains(r#"upright="1""#), "s1={s1}");
        assert!(
            s1.contains(r#"<a:buAutoNum type="arabicPeriod" startAt="5"/>"#),
            "s1={s1}"
        );
        assert!(s1.contains(r#"<a:buChar char="★"/>"#), "s1={s1}");
        assert!(s1.contains(r#"<a:ln w="19050"><a:solidFill><a:srgbClr val="CC0000"/></a:solidFill></a:ln><a:solidFill>"#), "s1={s1}");
        assert!(s1.contains(r#"<a:glow rad="101600"><a:srgbClr val="FFCC00"><a:alpha val="60000"/></a:srgbClr></a:glow>"#), "s1={s1}");
        assert!(s1.contains(r#"defTabSz="685800""#), "s1={s1}");

        let back = read_pptx_bytes(&bytes).unwrap();
        assert!(back.remove_personal_info_on_save);
        let sl = &back.slides[0];
        let e0 = &sl.elements[0];
        assert!(e0.lock_aspect_ratio);
        assert!(e0.text_upright);
        assert_eq!(e0.list_kind, "numbered");
        assert_eq!(e0.bullet_start_at, 5);
        assert!((e0.para_left_indent_pt - 42.0).abs() < 0.1);
        assert!((e0.para_first_line_indent_pt + 24.0).abs() < 0.1);
        assert!((e0.para_def_tab_sz_pt - 54.0).abs() < 0.1);
        assert_eq!(e0.text_outline_color, "#CC0000");
        assert!((e0.text_outline_pt - 1.5).abs() < 0.1);
        assert_eq!(e0.text_glow_color, "#FFCC00");
        assert!((e0.text_glow_radius_pt - 8.0).abs() < 0.1);

        let e1 = &sl.elements[1];
        assert!(e1.hidden);

        let e2 = &sl.elements[2];
        assert_eq!(e2.list_kind, "bullet");
        assert_eq!(e2.bullet_char, "★");
        assert_eq!(e2.text, "Star Bullet Alpha\nStar Bullet Beta");
    }

    #[test]
    fn test_r34_ppt16_arrowheads_text_alpha_bullet_font_3d_extrusion_and_table_banding_roundtrip() {
        let deck = PptDeckModel {
            slides: vec![PptSlide {
                elements: vec![
                    PptElement {
                        id: "e_arrow".into(),
                        kind: "line".into(),
                        x_pt: 40.0,
                        y_pt: 50.0,
                        w_pt: 300.0,
                        h_pt: 4.0,
                        stroke_color: "#1133AA".into(),
                        stroke_pt: 3.0,
                        start_arrow: true,
                        start_arrow_type: "diamond".into(),
                        start_arrow_w: "lg".into(),
                        start_arrow_len: "lg".into(),
                        end_arrow: true,
                        end_arrow_type: "stealth".into(),
                        end_arrow_w: "sm".into(),
                        end_arrow_len: "med".into(),
                        ..Default::default()
                    },
                    PptElement {
                        id: "e_txt".into(),
                        kind: "textbox".into(),
                        x_pt: 40.0,
                        y_pt: 110.0,
                        w_pt: 340.0,
                        h_pt: 90.0,
                        text: "Alpha Bullet Line".into(),
                        text_color: "#1133CC".into(),
                        text_opacity: 0.6,
                        list_kind: "bullet".into(),
                        bullet_char: "◆".into(),
                        bullet_font: "Georgia".into(),
                        ..Default::default()
                    },
                    PptElement {
                        id: "e_3d".into(),
                        kind: "rect".into(),
                        x_pt: 420.0,
                        y_pt: 50.0,
                        w_pt: 180.0,
                        h_pt: 110.0,
                        fill_color: "#2266BB".into(),
                        extrusion_pt: 24.0,
                        contour_pt: 2.5,
                        material_preset: "metal".into(),
                        ..Default::default()
                    },
                    PptElement {
                        id: "e_tbl".into(),
                        kind: "table".into(),
                        x_pt: 40.0,
                        y_pt: 240.0,
                        w_pt: 420.0,
                        h_pt: 140.0,
                        table_rows: vec![
                            vec!["Metric".into(), "Q1".into(), "Total".into()],
                            vec!["Sales".into(), "120".into(), "240".into()],
                            vec!["Sum".into(), "120".into(), "240".into()],
                        ],
                        table_last_row: true,
                        table_first_col: true,
                        table_last_col: true,
                        table_band_col: true,
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };

        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        assert!(
            s1.contains(r#"<a:headEnd type="diamond" w="lg" len="lg"/>"#),
            "s1={s1}"
        );
        assert!(
            s1.contains(r#"<a:tailEnd type="stealth" w="sm" len="med"/>"#),
            "s1={s1}"
        );
        assert!(s1.contains(r#"<a:buFont typeface="Georgia"/>"#), "s1={s1}");
        assert!(
            s1.contains(r#"<a:srgbClr val="1133CC"><a:alpha val="60000"/></a:srgbClr>"#),
            "s1={s1}"
        );
        assert!(
            s1.contains(r#"<a:sp3d extrusionH="304800" contourW="31750" prstMaterial="metal"/>"#),
            "s1={s1}"
        );
        assert!(s1.contains(r#"<a:tblPr firstRow="1" firstCol="1" lastRow="1" lastCol="1" bandRow="1" bandCol="1"/>"#), "s1={s1}");

        let back = read_pptx_bytes(&bytes).unwrap();
        let sl = &back.slides[0];
        let ea = &sl.elements[0];
        assert!(ea.start_arrow);
        assert_eq!(ea.start_arrow_type, "diamond");
        assert_eq!(ea.start_arrow_w, "lg");
        assert_eq!(ea.start_arrow_len, "lg");
        assert!(ea.end_arrow);
        assert_eq!(ea.end_arrow_type, "stealth");
        assert_eq!(ea.end_arrow_w, "sm");
        assert_eq!(ea.end_arrow_len, "med");

        let et = &sl.elements[1];
        assert_eq!(et.text_color, "#1133CC");
        assert!((et.text_opacity - 0.6).abs() < 0.01);
        assert_eq!(et.bullet_font, "Georgia");
        assert_eq!(et.bullet_char, "◆");

        let e3 = &sl.elements[2];
        assert!((e3.extrusion_pt - 24.0).abs() < 0.1);
        assert!((e3.contour_pt - 2.5).abs() < 0.1);
        assert_eq!(e3.material_preset, "metal");

        let tbl = &sl.elements[3];
        assert!(tbl.table_last_row);
        assert!(tbl.table_first_col);
        assert!(tbl.table_last_col);
        assert!(tbl.table_band_col);
    }

    #[test]
    fn test_r35_ppt16_app_props_3d_camera_bevel_bottom_roman_list_transition_dur_and_duotone_roundtrip(
    ) {
        let mut media = HashMap::new();
        media.insert(
            "sample.png".to_string(),
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=".to_string(),
        );
        let deck = PptDeckModel {
            presentation_format: "On-screen Show (16:9)".into(),
            doc_manager: "VP Engineering".into(),
            doc_company: "HMS Technology Corp".into(),
            doc_hyperlink_base: "https://hms.pro.vn/decks/".into(),
            media,
            slides: vec![PptSlide {
                transition: "fade".into(),
                transition_duration_ms: 1750,
                elements: vec![
                    PptElement {
                        id: "e_3d".into(),
                        kind: "rect".into(),
                        x_pt: 50.0,
                        y_pt: 50.0,
                        w_pt: 200.0,
                        h_pt: 120.0,
                        fill_color: "#2255AA".into(),
                        camera_preset: "orthographicFront".into(),
                        camera_rot_lat_deg: 330.0,
                        camera_rot_lon_deg: 335.0,
                        camera_rot_rev_deg: 350.0,
                        light_rig: "legacyFlat3".into(),
                        light_dir: "tl".into(),
                        bevel_preset: "relaxedInset".into(),
                        bevel_width_pt: 6.0,
                        bevel_height_pt: 4.0,
                        bevel_bottom_preset: "cross".into(),
                        bevel_bottom_width_pt: 5.0,
                        bevel_bottom_height_pt: 3.0,
                        ..Default::default()
                    },
                    PptElement {
                        id: "e_roman".into(),
                        kind: "textbox".into(),
                        x_pt: 280.0,
                        y_pt: 50.0,
                        w_pt: 320.0,
                        h_pt: 140.0,
                        text: "First Roman Item\nSecond Roman Item".into(),
                        list_kind: "numbered".into(),
                        bullet_num_type: "romanUcPeriod".into(),
                        bullet_start_at: 3,
                        para_right_indent_pt: 24.0,
                        ..Default::default()
                    },
                    PptElement {
                        id: "e_img".into(),
                        kind: "image".into(),
                        x_pt: 50.0,
                        y_pt: 210.0,
                        w_pt: 200.0,
                        h_pt: 140.0,
                        image_name: "sample.png".into(),
                        img_duotone_dark: "#1E3A8A".into(),
                        img_duotone_light: "#FDE68A".into(),
                        img_blur_pt: 4.5,
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };

        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();

        let axml = read_zip_text(&mut zf, "docProps/app.xml").unwrap();
        assert!(
            axml.contains("<PresentationFormat>On-screen Show (16:9)</PresentationFormat>"),
            "axml={axml}"
        );
        assert!(
            axml.contains("<Manager>VP Engineering</Manager>"),
            "axml={axml}"
        );
        assert!(
            axml.contains("<Company>HMS Technology Corp</Company>"),
            "axml={axml}"
        );
        assert!(
            axml.contains("<HyperlinkBase>https://hms.pro.vn/decks/</HyperlinkBase>"),
            "axml={axml}"
        );

        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        assert!(
            s1.contains(r#"<a:rot lat="19800000" lon="20100000" rev="21000000"/>"#),
            "s1={s1}"
        );
        assert!(
            s1.contains(r#"<a:lightRig rig="legacyFlat3" dir="tl"/>"#),
            "s1={s1}"
        );
        assert!(
            s1.contains(r#"<a:bevelB w="63500" h="38100" prst="cross"/>"#),
            "s1={s1}"
        );
        assert!(s1.contains(r#"marR="304800""#), "s1={s1}");
        assert!(
            s1.contains(r#"<a:buAutoNum type="romanUcPeriod" startAt="3"/>"#),
            "s1={s1}"
        );
        assert!(s1.contains(r#"p14:dur="1750""#), "s1={s1}");
        assert!(s1.contains(r#"<a:blur rad="57150"/>"#), "s1={s1}");
        assert!(
            s1.contains(
                r#"<a:duotone><a:srgbClr val="1E3A8A"/><a:srgbClr val="FDE68A"/></a:duotone>"#
            ),
            "s1={s1}"
        );

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.presentation_format, "On-screen Show (16:9)");
        assert_eq!(back.doc_manager, "VP Engineering");
        assert_eq!(back.doc_company, "HMS Technology Corp");
        assert_eq!(back.doc_hyperlink_base, "https://hms.pro.vn/decks/");
        let sl = &back.slides[0];
        assert_eq!(sl.transition, "fade");
        assert_eq!(sl.transition_duration_ms, 1750);

        let e3 = &sl.elements[0];
        assert_eq!(e3.camera_preset, "orthographicFront");
        assert!((e3.camera_rot_lat_deg - 330.0).abs() < 0.05);
        assert!((e3.camera_rot_lon_deg - 335.0).abs() < 0.05);
        assert!((e3.camera_rot_rev_deg - 350.0).abs() < 0.05);
        assert_eq!(e3.light_rig, "legacyFlat3");
        assert_eq!(e3.light_dir, "tl");
        assert_eq!(e3.bevel_bottom_preset, "cross");
        assert!((e3.bevel_bottom_width_pt - 5.0).abs() < 0.1);
        assert!((e3.bevel_bottom_height_pt - 3.0).abs() < 0.1);

        let er = &sl.elements[1];
        assert_eq!(er.list_kind, "numbered");
        assert_eq!(er.bullet_num_type, "romanUcPeriod");
        assert_eq!(er.bullet_start_at, 3);
        assert!((er.para_right_indent_pt - 24.0).abs() < 0.1);

        let ei = &sl.elements[2];
        assert_eq!(ei.img_duotone_dark, "#1E3A8A");
        assert_eq!(ei.img_duotone_light, "#FDE68A");
        assert!((ei.img_blur_pt - 4.5).abs() < 0.1);
    }

    #[test]
    fn round36_ppt16_core_notes_master_3d_colors_radial_grad_lvl_click_action_and_chart_dlbls_roundtrip(
    ) {
        let deck = PptDeckModel {
            doc_title: "Round 36 Deck".into(),
            doc_author: "HMS Author".into(),
            doc_keywords: "hms, ppt16, r36".into(),
            doc_description: "Round 36 PowerPoint parity".into(),
            doc_status: "Approved".into(),
            doc_last_modified_by: "HMS Reviewer".into(),
            doc_revision: "12".into(),
            doc_created_utc: "2026-12-01T08:00:00Z".into(),
            doc_modified_utc: "2026-12-05T16:00:00Z".into(),
            notes_header: "HMS Notes Header".into(),
            notes_footer: "HMS Notes Footer".into(),
            notes_date: "2026-12-05".into(),
            slides: vec![PptSlide {
                notes: "Presenter note with NotesMaster headers".into(),
                elements: vec![
                    PptElement {
                        id: "e_3d_clr".into(),
                        kind: "rect".into(),
                        x_pt: 50.0,
                        y_pt: 50.0,
                        w_pt: 200.0,
                        h_pt: 120.0,
                        fill_color: "#185ABD".into(),
                        extrusion_pt: 18.0,
                        contour_pt: 2.5,
                        extrusion_color: "#1E3A8A".into(),
                        contour_color: "#F59E0B".into(),
                        ..Default::default()
                    },
                    PptElement {
                        id: "e_rad".into(),
                        kind: "ellipse".into(),
                        x_pt: 280.0,
                        y_pt: 50.0,
                        w_pt: 160.0,
                        h_pt: 160.0,
                        fill_color: "#FFFFFF".into(),
                        fill_gradient_mid_color: "#3B82F6".into(),
                        fill_gradient_mid_pos: 0.45,
                        fill_gradient_end: "#185ABD".into(),
                        fill_gradient_type: "circle".into(),
                        ..Default::default()
                    },
                    PptElement {
                        id: "e_lvl".into(),
                        kind: "textbox".into(),
                        x_pt: 50.0,
                        y_pt: 210.0,
                        w_pt: 320.0,
                        h_pt: 80.0,
                        text: "Nested Outline Level 2".into(),
                        para_indent_level: 2,
                        click_action: "nextslide".into(),
                        click_tooltip: "Advance deck".into(),
                        ..Default::default()
                    },
                    PptElement {
                        id: "e_donut".into(),
                        kind: "chart".into(),
                        x_pt: 470.0,
                        y_pt: 40.0,
                        w_pt: 420.0,
                        h_pt: 340.0,
                        chart: Some(PptChartData {
                            chart_type: "doughnut".into(),
                            title: "Revenue Mix".into(),
                            categories: vec!["Q1".into(), "Q2".into(), "Q3".into()],
                            series: vec![PptChartSeries {
                                name: "Share".into(),
                                values: vec![35.0, 40.0, 25.0],
                                color: "#185ABD".into(),
                                smooth: false,
                                ..Default::default()
                            }],
                            show_data_labels: true,
                            data_label_show_cat_name: true,
                            data_label_show_ser_name: false,
                            data_label_show_percent: true,
                            data_label_show_leader_lines: true,
                            data_label_pos: "outEnd".into(),
                            doughnut_hole_size: 65,
                            pie_first_slice_ang: 90,
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                    PptElement {
                        id: "e5".into(),
                        kind: "chart".into(),
                        x_pt: 500.0,
                        y_pt: 320.0,
                        w_pt: 380.0,
                        h_pt: 200.0,
                        chart: Some(PptChartData {
                            chart_type: "pie".into(),
                            title: "Regional Share".into(),
                            categories: vec!["VN".into(), "SG".into()],
                            series: vec![PptChartSeries {
                                name: "Mix".into(),
                                values: vec![60.0, 40.0],
                                color: "#185ABD".into(),
                                smooth: false,
                                ..Default::default()
                            }],
                            show_data_labels: true,
                            data_label_pos: "outEnd".into(),
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };

        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();

        let cxml = read_zip_text(&mut zf, "docProps/core.xml").unwrap();
        assert!(
            cxml.contains("<cp:keywords>hms, ppt16, r36</cp:keywords>"),
            "cxml={cxml}"
        );
        assert!(
            cxml.contains("<dc:description>Round 36 PowerPoint parity</dc:description>"),
            "cxml={cxml}"
        );
        assert!(
            cxml.contains("<cp:contentStatus>Approved</cp:contentStatus>"),
            "cxml={cxml}"
        );
        assert!(
            cxml.contains("<cp:lastModifiedBy>HMS Reviewer</cp:lastModifiedBy>"),
            "cxml={cxml}"
        );
        assert!(
            cxml.contains("<cp:revision>12</cp:revision>"),
            "cxml={cxml}"
        );
        assert!(cxml.contains(r#"<dcterms:created xsi:type="dcterms:W3CDTF">2026-12-01T08:00:00Z</dcterms:created>"#), "cxml={cxml}");

        let nm = read_zip_text(&mut zf, "ppt/notesMasters/notesMaster1.xml").unwrap();
        assert!(nm.contains("HMS Notes Header"), "nm={nm}");
        assert!(nm.contains("HMS Notes Footer"), "nm={nm}");
        assert!(nm.contains("2026-12-05"), "nm={nm}");

        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        assert!(
            s1.contains(r#"<a:extrusionClr><a:srgbClr val="1E3A8A"/></a:extrusionClr>"#),
            "s1={s1}"
        );
        assert!(
            s1.contains(r#"<a:contourClr><a:srgbClr val="F59E0B"/></a:contourClr>"#),
            "s1={s1}"
        );
        assert!(
            s1.contains(r#"<a:gs pos="45000"><a:srgbClr val="3B82F6"/></a:gs>"#),
            "s1={s1}"
        );
        assert!(s1.contains(r#"<a:path path="circle">"#), "s1={s1}");
        assert!(s1.contains(r#"lvl="2""#), "s1={s1}");
        assert!(
            s1.contains(
                r#"action="ppaction://hlinkshowjump?jump=nextslide" tooltip="Advance deck""#
            ),
            "s1={s1}"
        );

        let ch1 = read_zip_text(&mut zf, "ppt/charts/chart1.xml").unwrap();
        assert!(
            !ch1.contains("<c:dLblPos"),
            "ECMA-376 forbids dLblPos on doughnutChart: ch1={ch1}"
        );
        assert!(ch1.contains(r#"<c:showCatName val="1"/>"#), "ch1={ch1}");
        assert!(ch1.contains(r#"<c:showPercent val="1"/>"#), "ch1={ch1}");
        assert!(ch1.contains(r#"<c:showLeaderLines val="1"/>"#), "ch1={ch1}");
        assert!(ch1.contains(r#"<c:firstSliceAng val="90"/>"#), "ch1={ch1}");
        assert!(ch1.contains(r#"<c:holeSize val="65"/>"#), "ch1={ch1}");
        let ch2 = read_zip_text(&mut zf, "ppt/charts/chart2.xml").unwrap();
        assert!(ch2.contains(r#"<c:dLblPos val="outEnd"/>"#), "ch2={ch2}");

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.doc_keywords, "hms, ppt16, r36");
        assert_eq!(back.doc_description, "Round 36 PowerPoint parity");
        assert_eq!(back.doc_status, "Approved");
        assert_eq!(back.doc_last_modified_by, "HMS Reviewer");
        assert_eq!(back.doc_revision, "12");
        assert_eq!(back.doc_created_utc, "2026-12-01T08:00:00Z");
        assert_eq!(back.doc_modified_utc, "2026-12-05T16:00:00Z");
        assert_eq!(back.notes_header, "HMS Notes Header");
        assert_eq!(back.notes_footer, "HMS Notes Footer");
        assert_eq!(back.notes_date, "2026-12-05");

        let sl = &back.slides[0];
        let e0 = &sl.elements[0];
        assert_eq!(e0.extrusion_color, "#1E3A8A");
        assert_eq!(e0.contour_color, "#F59E0B");
        let e1 = &sl.elements[1];
        assert_eq!(e1.fill_gradient_type, "circle");
        assert_eq!(e1.fill_gradient_mid_color, "#3B82F6");
        assert!((e1.fill_gradient_mid_pos - 0.45).abs() < 0.01);
        assert_eq!(e1.fill_gradient_end, "#185ABD");
        let e2 = &sl.elements[2];
        assert_eq!(e2.para_indent_level, 2);
        assert_eq!(e2.click_action, "nextslide");
        assert_eq!(e2.click_tooltip, "Advance deck");
        let ch_back = sl.elements[3].chart.as_ref().unwrap();
        assert!(ch_back.show_data_labels);
        assert!(ch_back.data_label_show_cat_name);
        assert!(ch_back.data_label_show_percent);
        assert!(ch_back.data_label_show_leader_lines);
        assert_eq!(ch_back.doughnut_hole_size, 65);
        assert_eq!(ch_back.pie_first_slice_ang, 90);
        let ch2_back = sl.elements[4].chart.as_ref().unwrap();
        assert_eq!(ch2_back.data_label_pos, "outEnd");
    }

    #[test]
    fn round37_ppt16_tags_anchor_ctr_autofit_scale_kern_buszpts_custdash_and_chart_ticks_lines_forecast_roundtrip(
    ) {
        let mut deck = PptDeckModel {
            tags: vec![
                ("HMS_RELEASE".into(), "R37-2026".into()),
                ("HMS_CHANNEL".into(), "Production".into()),
            ],
            ..Default::default()
        };
        deck.slides[0].tags = vec![("SLIDE_ROLE".into(), "Executive_Chart".into())];
        deck.slides[0].elements.push(PptElement {
            id: "r37_tb".into(),
            kind: "rect".into(),
            x_pt: 40.0,
            y_pt: 40.0,
            w_pt: 380.0,
            h_pt: 150.0,
            text: "Alpha KPI\nBeta Forecast".into(),
            font_family: "Segoe UI".into(),
            font_size_pt: 18.0,
            text_color: "#0F172A".into(),
            fill_color: "#F8FAFC".into(),
            stroke_color: "#185ABD".into(),
            stroke_pt: 2.0,
            stroke_custom_dash: vec![(400, 200), (100, 200)],
            text_anchor_ctr: true,
            text_autofit: "shrink".into(),
            autofit_font_scale_pct: 80.0,
            autofit_ln_spc_reduction_pct: 20.0,
            kern_pt: 12.0,
            list_kind: "bullet".into(),
            bullet_size_pt: 18.0,
            ..Default::default()
        });
        deck.slides[0].elements.push(PptElement {
            id: "r37_chart".into(),
            kind: "chart".into(),
            x_pt: 450.0,
            y_pt: 40.0,
            w_pt: 470.0,
            h_pt: 320.0,
            chart: Some(PptChartData {
                chart_type: "line_markers".into(),
                title: "Q1-Q4 Open vs Close Forecast".into(),
                categories: vec!["Q1".into(), "Q2".into(), "Q3".into(), "Q4".into()],
                series: vec![
                    PptChartSeries {
                        name: "Open".into(),
                        values: vec![100.0, 125.0, 118.0, 142.0],
                        color: "#185ABD".into(),
                        smooth: false,
                        ..Default::default()
                    },
                    PptChartSeries {
                        name: "Close".into(),
                        values: vec![120.0, 115.0, 148.0, 175.0],
                        color: "#10B981".into(),
                        smooth: false,
                        ..Default::default()
                    },
                ],
                major_tick_mark: "cross".into(),
                minor_tick_mark: "in".into(),
                drop_lines: true,
                hi_low_lines: true,
                up_down_bars: true,
                up_down_gap_width: 120,
                trendline_type: "linear".into(),
                trendline_forward: 2.0,
                trendline_backward: 0.5,
                trendline_intercept: Some(80.0),
                ..Default::default()
            }),
            ..Default::default()
        });

        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();

        let ct = read_zip_text(&mut zf, "[Content_Types].xml").unwrap();
        assert!(ct.contains(r#"PartName="/ppt/tags/tag1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tags+xml""#), "ct={ct}");
        assert!(ct.contains(r#"PartName="/ppt/tags/tag2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tags+xml""#), "ct={ct}");

        let pxml = read_zip_text(&mut zf, "ppt/presentation.xml").unwrap();
        assert!(pxml.contains("<p:custDataLst><p:tags "), "pxml={pxml}");
        let t1 = read_zip_text(&mut zf, "ppt/tags/tag1.xml").unwrap();
        assert!(
            t1.contains(r#"<p:tag name="HMS_RELEASE" val="R37-2026"/>"#),
            "t1={t1}"
        );
        let t2 = read_zip_text(&mut zf, "ppt/tags/tag2.xml").unwrap();
        assert!(
            t2.contains(r#"<p:tag name="SLIDE_ROLE" val="Executive_Chart"/>"#),
            "t2={t2}"
        );

        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        assert!(s1.contains(r#"anchorCtr="1""#), "s1={s1}");
        assert!(
            s1.contains(r#"<a:normAutofit fontScale="80000" lnSpcReduction="20000"/>"#),
            "s1={s1}"
        );
        assert!(s1.contains(r#"kern="1200""#), "s1={s1}");
        assert!(s1.contains(r#"<a:buSzPts val="1800"/>"#), "s1={s1}");
        assert!(s1.contains(r#"<a:custDash><a:ds d="400000" sp="200000"/><a:ds d="100000" sp="200000"/></a:custDash>"#), "s1={s1}");
        assert!(s1.contains("</p:spTree><p:custDataLst><p:tags "), "s1={s1}");

        let ch1 = read_zip_text(&mut zf, "ppt/charts/chart1.xml").unwrap();
        assert!(
            ch1.contains(r#"<c:majorTickMark val="cross"/>"#),
            "ch1={ch1}"
        );
        assert!(ch1.contains(r#"<c:minorTickMark val="in"/>"#), "ch1={ch1}");
        assert!(ch1.contains("<c:dropLines/><c:hiLowLines/><c:upDownBars><c:gapWidth val=\"120\"/></c:upDownBars><c:marker val=\"1\"/>"), "ch1={ch1}");
        assert!(ch1.contains(r#"<c:trendline><c:trendlineType val="linear"/><c:forward val="2"/><c:backward val="0.5"/><c:intercept val="80"/><c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>"#), "ch1={ch1}");

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.tags, deck.tags);
        assert_eq!(back.slides[0].tags, deck.slides[0].tags);
        let e0 = &back.slides[0].elements[0];
        assert!(e0.text_anchor_ctr);
        assert_eq!(e0.text_autofit, "shrink");
        assert!((e0.autofit_font_scale_pct - 80.0).abs() < 0.05);
        assert!((e0.autofit_ln_spc_reduction_pct - 20.0).abs() < 0.05);
        assert!((e0.kern_pt - 12.0).abs() < 0.05);
        assert!((e0.bullet_size_pt - 18.0).abs() < 0.05);
        assert_eq!(e0.stroke_custom_dash, vec![(400, 200), (100, 200)]);

        let ch_back = back.slides[0].elements[1].chart.as_ref().unwrap();
        assert_eq!(ch_back.major_tick_mark, "cross");
        assert_eq!(ch_back.minor_tick_mark, "in");
        assert!(ch_back.drop_lines);
        assert!(ch_back.hi_low_lines);
        assert!(ch_back.up_down_bars);
        assert_eq!(ch_back.up_down_gap_width, 120);
        assert!((ch_back.trendline_forward - 2.0).abs() < 1e-6);
        assert!((ch_back.trendline_backward - 0.5).abs() < 1e-6);
        assert_eq!(ch_back.trendline_intercept, Some(80.0));
    }

    #[test]
    fn round38_ppt16_photo_album_modify_verifier_body_rot_img_alpha_clrchange_and_chart_view3d_dispunits_serlines_roundtrip(
    ) {
        let mut deck = PptDeckModel {
            doc_title: "HMS R38 Presentation".into(),
            photo_album_bw: true,
            photo_album_show_captions: true,
            photo_album_layout: "2pic".into(),
            photo_album_frame: "frameStyle2".into(),
            modify_verifier_algorithm: "SHA-512".into(),
            modify_verifier_salt_b64: "SE1TX1IzOF9TQUxUXzE2Qg==".into(),
            modify_verifier_hash_b64: "SE1TX1IzOF9IQVNIX1NIQTUxMg==".into(),
            modify_verifier_spin_count: 100000,
            ..Default::default()
        };
        let tiny_png_b64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC";
        deck.media
            .insert("r38_logo.png".into(), tiny_png_b64.into());

        deck.slides[0].elements.push(PptElement {
            id: "tb_rot".into(),
            kind: "textbox".into(),
            x_pt: 40.0,
            y_pt: 28.0,
            w_pt: 320.0,
            h_pt: 70.0,
            text: "Rotated WordArt Text".into(),
            text_body_rot_deg: -15.0,
            text_compat_ln_spc: true,
            text_force_aa: true,
            text_from_wordart: true,
            ..Default::default()
        });
        deck.slides[0].elements.push(PptElement {
            id: "img_fx".into(),
            kind: "image".into(),
            x_pt: 380.0,
            y_pt: 28.0,
            w_pt: 120.0,
            h_pt: 70.0,
            image_name: "r38_logo.png".into(),
            img_alpha_pct: 65.0,
            img_clr_repl_from: "#FF0000".into(),
            img_clr_repl_to: "#185ABD".into(),
            ..Default::default()
        });
        deck.slides[0].elements.push(PptElement {
            id: "cht_3d".into(),
            kind: "chart".into(),
            x_pt: 40.0,
            y_pt: 120.0,
            w_pt: 420.0,
            h_pt: 360.0,
            chart: Some(PptChartData {
                chart_type: "bar".into(),
                title: "FY26 3D Revenue".into(),
                categories: vec!["Q1".into(), "Q2".into(), "Q3".into(), "Q4".into()],
                series: vec![PptChartSeries {
                    name: "North".into(),
                    values: vec![12000.0, 18500.0, 21000.0, 27500.0],
                    color: "#185ABD".into(),
                    smooth: false,
                    ..Default::default()
                }],
                view_3d: true,
                view_3d_rot_x: 20,
                view_3d_rot_y: 30,
                view_3d_perspective: 24,
                view_3d_right_angle_axes: false,
                display_units: "thousands".into(),
                show_dlbls_over_max: true,
                val_axis_crosses: "min".into(),
                val_axis_cross_between: "midCat".into(),
                ..Default::default()
            }),
            ..Default::default()
        });
        deck.slides[0].elements.push(PptElement {
            id: "cht_serlines".into(),
            kind: "chart".into(),
            x_pt: 490.0,
            y_pt: 120.0,
            w_pt: 420.0,
            h_pt: 360.0,
            chart: Some(PptChartData {
                chart_type: "bar_stacked".into(),
                title: "Stacked Series Lines".into(),
                categories: vec!["Q1".into(), "Q2".into(), "Q3".into()],
                series: vec![
                    PptChartSeries {
                        name: "Core".into(),
                        values: vec![40.0, 55.0, 62.0],
                        color: "#185ABD".into(),
                        smooth: false,
                        ..Default::default()
                    },
                    PptChartSeries {
                        name: "Cloud".into(),
                        values: vec![25.0, 35.0, 48.0],
                        color: "#0D9488".into(),
                        smooth: false,
                        ..Default::default()
                    },
                ],
                series_lines: true,
                cat_axis_crosses: "max".into(),
                ..Default::default()
            }),
            ..Default::default()
        });

        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();

        let pxml = read_zip_text(&mut zf, "ppt/presentation.xml").unwrap();
        assert!(
            pxml.contains(
                r#"<p:photoAlbum bw="1" showCaptions="1" layout="2pic" frame="frameStyle2"/>"#
            ),
            "pxml={pxml}"
        );
        assert!(pxml.contains(r#"<p:modifyVerifier "#), "pxml={pxml}");
        assert!(pxml.contains(r#"algorithmName="SHA-512""#), "pxml={pxml}");
        assert!(pxml.find("<p:photoAlbum").unwrap() < pxml.find("<p:modifyVerifier").unwrap());

        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        assert!(s1.contains(r#"rot="-900000""#), "s1={s1}");
        assert!(s1.contains(r#"compatLnSpc="1""#), "s1={s1}");
        assert!(s1.contains(r#"forceAA="1""#), "s1={s1}");
        assert!(s1.contains(r#"fromWordArt="1""#), "s1={s1}");
        assert!(s1.contains(r#"<a:alphaModFix amt="65000"/>"#), "s1={s1}");
        assert!(
            s1.contains(r#"<a:clrChange><a:clrFrom><a:srgbClr val="FF0000"/></a:clrFrom><a:clrTo><a:srgbClr val="185ABD"/></a:clrTo></a:clrChange>"#),
            "s1={s1}"
        );

        let ch1 = read_zip_text(&mut zf, "ppt/charts/chart1.xml").unwrap();
        assert!(
            ch1.contains(r#"<c:view3D><c:rotX val="20"/><c:rotY val="30"/><c:rAngAx val="0"/><c:perspective val="24"/></c:view3D><c:floor><c:thickness val="0"/></c:floor><c:sideWall><c:thickness val="0"/></c:sideWall><c:backWall><c:thickness val="0"/></c:backWall><c:plotArea>"#),
            "ch1={ch1}"
        );
        assert!(ch1.contains("<c:bar3DChart>"), "ch1={ch1}");
        assert!(
            ch1.contains(
                r#"<c:dispUnits><c:builtInUnit val="thousands"/><c:dispUnitsLbl/></c:dispUnits>"#
            ),
            "ch1={ch1}"
        );
        assert!(ch1.contains(r#"<c:crosses val="min"/>"#), "ch1={ch1}");
        assert!(
            ch1.contains(r#"<c:crossBetween val="midCat"/>"#),
            "ch1={ch1}"
        );
        assert!(
            ch1.contains(r#"<c:showDLblsOverMax val="1"/>"#),
            "ch1={ch1}"
        );

        let ch2 = read_zip_text(&mut zf, "ppt/charts/chart2.xml").unwrap();
        assert!(
            ch2.contains(r#"<c:overlap val="100"/><c:serLines/><c:axId val="1001"/>"#),
            "ch2={ch2}"
        );
        assert!(ch2.contains(r#"<c:crosses val="max"/>"#), "ch2={ch2}");

        let back = read_pptx_bytes(&bytes).unwrap();
        assert!(back.photo_album_bw);
        assert!(back.photo_album_show_captions);
        assert_eq!(back.photo_album_layout, "2pic");
        assert_eq!(back.photo_album_frame, "frameStyle2");
        assert_eq!(back.modify_verifier_algorithm, "SHA-512");
        assert_eq!(back.modify_verifier_salt_b64, deck.modify_verifier_salt_b64);
        assert_eq!(back.modify_verifier_hash_b64, deck.modify_verifier_hash_b64);
        assert_eq!(back.modify_verifier_spin_count, 100000);

        let e0 = &back.slides[0].elements[0];
        assert!((e0.text_body_rot_deg - (-15.0)).abs() < 0.05);
        assert!(e0.text_compat_ln_spc);
        assert!(e0.text_force_aa);
        assert!(e0.text_from_wordart);

        let e1 = &back.slides[0].elements[1];
        assert!((e1.img_alpha_pct - 65.0).abs() < 0.05);
        assert_eq!(e1.img_clr_repl_from, "#FF0000");
        assert_eq!(e1.img_clr_repl_to, "#185ABD");
        assert!(e1.img_transparent_color.is_empty());

        let c1_back = back.slides[0].elements[2].chart.as_ref().unwrap();
        assert!(c1_back.view_3d);
        assert_eq!(c1_back.view_3d_rot_x, 20);
        assert_eq!(c1_back.view_3d_rot_y, 30);
        assert_eq!(c1_back.view_3d_perspective, 24);
        assert!(!c1_back.view_3d_right_angle_axes);
        assert_eq!(c1_back.display_units, "thousands");
        assert!(c1_back.show_dlbls_over_max);
        assert_eq!(c1_back.val_axis_crosses, "min");
        assert_eq!(c1_back.val_axis_cross_between, "midCat");

        let c2_back = back.slides[0].elements[3].chart.as_ref().unwrap();
        assert!(c2_back.series_lines);
        assert_eq!(c2_back.cat_axis_crosses, "max");
    }

    #[test]
    fn round39_ppt16_combo_secondary_axis_bubble_prst_shdw_and_anim_repeat_roundtrip() {
        let deck = PptDeckModel {
            slides: vec![PptSlide {
                bg_color: "#FFFFFF".into(),
                elements: vec![
                    PptElement {
                        id: "el_box".into(),
                        kind: "roundRect".into(),
                        x_pt: 40.0,
                        y_pt: 20.0,
                        w_pt: 420.0,
                        h_pt: 48.0,
                        text: "R39 Combo & Preset Shadow".into(),
                        preset_shadow: "shdw14".into(),
                        preset_shadow_color: "#1E3A8A".into(),
                        animation: "fade".into(),
                        animation_repeat_count: 2,
                        animation_auto_reverse: true,
                        ..Default::default()
                    },
                    PptElement {
                        id: "el_combo".into(),
                        kind: "chart".into(),
                        x_pt: 40.0,
                        y_pt: 90.0,
                        w_pt: 440.0,
                        h_pt: 380.0,
                        chart: Some(PptChartData {
                            chart_type: "bar".into(),
                            title: "Revenue vs Margin %".into(),
                            categories: vec!["Q1".into(), "Q2".into(), "Q3".into(), "Q4".into()],
                            val_axis_title: "Revenue ($M)".into(),
                            secondary_val_axis_title: "Margin (%)".into(),
                            series: vec![
                                PptChartSeries {
                                    name: "Revenue".into(),
                                    values: vec![120.0, 150.0, 180.0, 210.0],
                                    color: "#185ABD".into(),
                                    ..Default::default()
                                },
                                PptChartSeries {
                                    name: "MarginPct".into(),
                                    values: vec![18.5, 22.0, 24.5, 29.0],
                                    color: "#D97706".into(),
                                    chart_type: "line_markers".into(),
                                    secondary_axis: true,
                                    ..Default::default()
                                },
                            ],
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                    PptElement {
                        id: "el_bubble".into(),
                        kind: "chart".into(),
                        x_pt: 500.0,
                        y_pt: 90.0,
                        w_pt: 420.0,
                        h_pt: 380.0,
                        chart: Some(PptChartData {
                            chart_type: "bubble".into(),
                            title: "Portfolio Bubble Matrix".into(),
                            bubble_scale: 80,
                            show_neg_bubbles: true,
                            bubble_size_represents: "w".into(),
                            bubble_3d: true,
                            series: vec![PptChartSeries {
                                name: "Products".into(),
                                x_values: vec![10.0, 20.0, 30.0, 40.0],
                                values: vec![15.0, 28.0, 42.0, 35.0],
                                bubble_sizes: vec![12.0, 25.0, 38.0, 18.0],
                                color: "#0F766E".into(),
                                ..Default::default()
                            }],
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };

        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        assert!(s1.contains(r#"<a:prstShdw prst="shdw14""#), "s1={s1}");
        assert!(s1.contains(r#"val="1E3A8A""#), "s1={s1}");
        assert!(s1.contains(r#"repeatCount="2000" autoRev="1""#), "s1={s1}");

        let ch1 = read_zip_text(&mut zf, "ppt/charts/chart1.xml").unwrap();
        assert!(ch1.contains("<c:barChart>"), "ch1={ch1}");
        assert!(ch1.contains("<c:lineChart>"), "ch1={ch1}");
        assert!(ch1.contains(r#"<c:axPos val="r"/>"#), "ch1={ch1}");
        assert!(ch1.contains(r#"<c:axId val="1004"/>"#), "ch1={ch1}");

        let ch2 = read_zip_text(&mut zf, "ppt/charts/chart2.xml").unwrap();
        assert!(ch2.contains("<c:bubbleChart>"), "ch2={ch2}");
        assert!(ch2.contains("<c:bubbleSize>"), "ch2={ch2}");
        assert!(ch2.contains(r#"<c:bubbleScale val="80"/>"#), "ch2={ch2}");
        assert!(ch2.contains(r#"<c:showNegBubbles val="1"/>"#), "ch2={ch2}");
        assert!(ch2.contains(r#"<c:sizeRepresents val="w"/>"#), "ch2={ch2}");
        assert!(ch2.contains(r#"<c:bubble3D val="1"/>"#), "ch2={ch2}");

        let back = read_pptx_bytes(&bytes).unwrap();
        let e0 = &back.slides[0].elements[0];
        assert_eq!(e0.preset_shadow, "shdw14");
        assert_eq!(e0.preset_shadow_color, "#1E3A8A");
        assert_eq!(e0.animation, "fade");
        assert_eq!(e0.animation_repeat_count, 2);
        assert!(e0.animation_auto_reverse);

        let c1_b = back.slides[0].elements[1].chart.as_ref().unwrap();
        assert_eq!(c1_b.chart_type, "bar");
        assert_eq!(c1_b.series.len(), 2);
        assert!(!c1_b.series[0].secondary_axis);
        assert!(c1_b.series[1].secondary_axis);
        assert_eq!(c1_b.series[1].chart_type, "line");
        assert_eq!(c1_b.secondary_val_axis_title, "Margin (%)");

        let c2_b = back.slides[0].elements[2].chart.as_ref().unwrap();
        assert_eq!(c2_b.chart_type, "bubble");
        assert_eq!(c2_b.bubble_scale, 80);
        assert!(c2_b.show_neg_bubbles);
        assert_eq!(c2_b.bubble_size_represents, "w");
        assert!(c2_b.bubble_3d);
        assert_eq!(c2_b.series[0].x_values, vec![10.0, 20.0, 30.0, 40.0]);
        assert_eq!(c2_b.series[0].bubble_sizes, vec![12.0, 25.0, 38.0, 18.0]);
    }

    #[test]
    fn round40_ppt16_table_merge_cxnsp_connectors_and_pie3d_dpt_roundtrip() {
        let deck = PptDeckModel {
            slides: vec![PptSlide {
                bg_color: "#FFFFFF".into(),
                elements: vec![
                    PptElement {
                        id: "tbl_r40".into(),
                        kind: "table".into(),
                        x_pt: 40.0,
                        y_pt: 60.0,
                        w_pt: 420.0,
                        h_pt: 190.0,
                        table_rows: vec![
                            vec!["Region".into(), "H1 Revenue".into(), "".into()],
                            vec!["North".into(), "420".into(), "480".into()],
                            vec!["".into(), "510".into(), "560".into()],
                        ],
                        table_merges: vec![
                            PptTableMerge {
                                row: 0,
                                col: 1,
                                row_span: 1,
                                col_span: 2,
                            },
                            PptTableMerge {
                                row: 1,
                                col: 0,
                                row_span: 2,
                                col_span: 1,
                            },
                        ],
                        table_cell_styles: vec![
                            PptTableCellStyle {
                                row: 0,
                                col: 1,
                                fill_color: "#1F4E79".into(),
                                text_color: "#FFFFFF".into(),
                                bold: Some(true),
                                align: "center".into(),
                                ..Default::default()
                            },
                            PptTableCellStyle {
                                row: 1,
                                col: 0,
                                fill_color: "#E8F1FA".into(),
                                text_color: "#1F4E79".into(),
                                bold: Some(true),
                                align: "center".into(),
                                ..Default::default()
                            },
                        ],
                        ..Default::default()
                    },
                    PptElement {
                        id: "cxn_elbow".into(),
                        kind: "connector_elbow".into(),
                        x_pt: 470.0,
                        y_pt: 95.0,
                        w_pt: 95.0,
                        h_pt: 55.0,
                        stroke_color: "#185ABD".into(),
                        stroke_pt: 2.25,
                        end_arrow: true,
                        ..Default::default()
                    },
                    PptElement {
                        id: "cxn_curved".into(),
                        kind: "connector_curved".into(),
                        x_pt: 470.0,
                        y_pt: 175.0,
                        w_pt: 95.0,
                        h_pt: 55.0,
                        stroke_color: "#0F766E".into(),
                        stroke_pt: 2.0,
                        stroke_dash: "dash".into(),
                        end_arrow: true,
                        ..Default::default()
                    },
                    PptElement {
                        id: "pie3d_r40".into(),
                        kind: "chart".into(),
                        x_pt: 575.0,
                        y_pt: 60.0,
                        w_pt: 350.0,
                        h_pt: 320.0,
                        chart: Some(PptChartData {
                            chart_type: "pie_3d".into(),
                            title: "Regional Share 3D".into(),
                            categories: vec![
                                "North".into(),
                                "Central".into(),
                                "South".into(),
                                "Export".into(),
                            ],
                            show_data_labels: true,
                            data_label_show_percent: true,
                            view_3d: true,
                            view_3d_rot_x: 32,
                            view_3d_rot_y: 25,
                            series: vec![PptChartSeries {
                                name: "Share".into(),
                                values: vec![38.0, 27.0, 22.0, 13.0],
                                data_points: vec![
                                    PptChartDataPoint {
                                        idx: 0,
                                        fill_color: "#185ABD".into(),
                                        explosion: 0,
                                    },
                                    PptChartDataPoint {
                                        idx: 1,
                                        fill_color: "#C43E1C".into(),
                                        explosion: 28,
                                    },
                                    PptChartDataPoint {
                                        idx: 2,
                                        fill_color: "#0F766E".into(),
                                        explosion: 0,
                                    },
                                    PptChartDataPoint {
                                        idx: 3,
                                        fill_color: "#D97706".into(),
                                        explosion: 10,
                                    },
                                ],
                                ..Default::default()
                            }],
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };

        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        assert!(s1.contains(r#"gridSpan="2""#), "s1={s1}");
        assert!(s1.contains(r#"hMerge="1""#), "s1={s1}");
        assert!(s1.contains(r#"rowSpan="2""#), "s1={s1}");
        assert!(s1.contains(r#"vMerge="1""#), "s1={s1}");
        assert!(s1.contains(r#"val="1F4E79""#), "s1={s1}");
        assert!(s1.contains(r#"<p:cxnSp>"#), "s1={s1}");
        assert!(s1.contains(r#"prst="bentConnector3""#), "s1={s1}");
        assert!(s1.contains(r#"prst="curvedConnector3""#), "s1={s1}");

        let ch1 = read_zip_text(&mut zf, "ppt/charts/chart1.xml").unwrap();
        assert!(ch1.contains("<c:pie3DChart>"), "ch1={ch1}");
        assert!(
            ch1.contains(r#"<c:view3D><c:rotX val="32"/><c:rotY val="25"/>"#),
            "ch1={ch1}"
        );
        assert!(ch1.contains(r#"<c:dPt><c:idx val="1"/><c:bubble3D val="0"/><c:explosion val="28"/><c:spPr><a:solidFill><a:srgbClr val="C43E1C"/></a:solidFill></c:spPr></c:dPt>"#), "ch1={ch1}");

        let back = read_pptx_bytes(&bytes).unwrap();
        let tbl_b = &back.slides[0].elements[0];
        assert_eq!(tbl_b.table_merges.len(), 2);
        assert_eq!(
            tbl_b.table_merges[0],
            PptTableMerge {
                row: 0,
                col: 1,
                row_span: 1,
                col_span: 2
            }
        );
        assert_eq!(
            tbl_b.table_merges[1],
            PptTableMerge {
                row: 1,
                col: 0,
                row_span: 2,
                col_span: 1
            }
        );
        assert!(tbl_b
            .table_cell_styles
            .iter()
            .any(|s| s.row == 0 && s.col == 1 && s.fill_color == "#1F4E79" && s.align == "center"));
        assert!(tbl_b.table_cell_styles.iter().any(|s| s.row == 1
            && s.col == 0
            && s.fill_color == "#E8F1FA"
            && s.text_color == "#1F4E79"));

        assert_eq!(back.slides[0].elements[1].kind, "connector_elbow");
        assert!(back.slides[0].elements[1].end_arrow);
        assert_eq!(back.slides[0].elements[2].kind, "connector_curved");
        assert_eq!(back.slides[0].elements[2].stroke_dash, "dash");

        let ch_b = back.slides[0].elements[3].chart.as_ref().unwrap();
        assert_eq!(ch_b.chart_type, "pie_3d");
        assert!(ch_b.view_3d);
        assert_eq!(ch_b.view_3d_rot_x, 32);
        assert_eq!(ch_b.view_3d_rot_y, 25);
        assert_eq!(ch_b.series[0].data_points.len(), 4);
        assert_eq!(
            ch_b.series[0].data_points[1],
            PptChartDataPoint {
                idx: 1,
                fill_color: "#C43E1C".into(),
                explosion: 28
            }
        );
    }

    #[test]
    fn round41_ppt16_of_pie_cust_geom_table_style_id_and_rpr_mouseover_roundtrip() {
        let deck = PptDeckModel {
            slide_width_pt: 960.0,
            slide_height_pt: 540.0,
            slides: vec![PptSlide {
                bg_color: "#F8FAFC".into(),
                elements: vec![
                    PptElement {
                        id: "ff1".into(),
                        kind: "freeform".into(),
                        x_pt: 36.0,
                        y_pt: 72.0,
                        w_pt: 200.0,
                        h_pt: 110.0,
                        fill_color: "#185ABD".into(),
                        stroke_color: "#0F2B5B".into(),
                        stroke_pt: 1.5,
                        text: "Freeform Chevron".into(),
                        text_color: "#FFFFFF".into(),
                        bold: true,
                        text_hover_url: "https://hms.pro.vn/docs".into(),
                        custom_path: vec![
                            PptPathCmd {
                                op: "M".into(),
                                pts: vec![[0.0, 0.0]],
                            },
                            PptPathCmd {
                                op: "L".into(),
                                pts: vec![[0.82, 0.0]],
                            },
                            PptPathCmd {
                                op: "L".into(),
                                pts: vec![[1.0, 0.5]],
                            },
                            PptPathCmd {
                                op: "L".into(),
                                pts: vec![[0.82, 1.0]],
                            },
                            PptPathCmd {
                                op: "L".into(),
                                pts: vec![[0.0, 1.0]],
                            },
                            PptPathCmd {
                                op: "L".into(),
                                pts: vec![[0.18, 0.5]],
                            },
                            PptPathCmd {
                                op: "Z".into(),
                                pts: vec![],
                            },
                        ],
                        ..Default::default()
                    },
                    PptElement {
                        id: "tbl_st".into(),
                        kind: "table".into(),
                        x_pt: 36.0,
                        y_pt: 210.0,
                        w_pt: 300.0,
                        h_pt: 110.0,
                        table_rows: vec![
                            vec!["Metric".into(), "Value".into()],
                            vec!["Uptime".into(), "99.98%".into()],
                        ],
                        table_style_id: "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}".into(),
                        ..Default::default()
                    },
                    PptElement {
                        id: "ofpie1".into(),
                        kind: "chart".into(),
                        x_pt: 380.0,
                        y_pt: 72.0,
                        w_pt: 520.0,
                        h_pt: 360.0,
                        chart: Some(PptChartData {
                            chart_type: "pie_of_pie".into(),
                            title: "Revenue Breakdown (Pie of Pie)".into(),
                            categories: vec![
                                "Core".into(),
                                "Cloud".into(),
                                "Services".into(),
                                "OEM".into(),
                                "Other".into(),
                            ],
                            gap_width: 150,
                            of_pie_split_type: "pos".into(),
                            of_pie_split_pos: 2.0,
                            of_pie_second_size: 75,
                            series: vec![PptChartSeries {
                                name: "Revenue".into(),
                                values: vec![45.0, 30.0, 12.0, 8.0, 5.0],
                                ..Default::default()
                            }],
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };

        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        assert!(s1.contains("<a:custGeom>"), "s1={s1}");
        assert!(
            s1.contains("<a:pathLst>") && s1.contains("<a:moveTo>") && s1.contains("<a:close/>"),
            "s1={s1}"
        );
        assert!(s1.contains("<a:hlinkMouseOver "), "s1={s1}");
        assert!(
            s1.contains("<a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId>"),
            "s1={s1}"
        );

        let ch1 = read_zip_text(&mut zf, "ppt/charts/chart1.xml").unwrap();
        assert!(ch1.contains("<c:ofPieChart>"), "ch1={ch1}");
        assert!(ch1.contains(r#"<c:ofPieType val="pie"/>"#), "ch1={ch1}");
        assert!(ch1.contains(r#"<c:splitType val="pos"/>"#), "ch1={ch1}");
        assert!(ch1.contains(r#"<c:splitPos val="2"/>"#), "ch1={ch1}");
        assert!(ch1.contains(r#"<c:secondPieSize val="75"/>"#), "ch1={ch1}");
        assert!(ch1.contains("<c:serLines/>"), "ch1={ch1}");

        let back = read_pptx_bytes(&bytes).unwrap();
        let ff_b = &back.slides[0].elements[0];
        assert_eq!(ff_b.kind, "freeform");
        assert_eq!(ff_b.custom_path.len(), 7);
        assert_eq!(ff_b.custom_path[0].op, "M");
        assert_eq!(ff_b.custom_path[6].op, "Z");
        assert_eq!(ff_b.text_hover_url, "https://hms.pro.vn/docs");

        let tbl_b = &back.slides[0].elements[1];
        assert_eq!(
            tbl_b.table_style_id,
            "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"
        );

        let ch_b = back.slides[0].elements[2].chart.as_ref().unwrap();
        assert_eq!(ch_b.chart_type, "pie_of_pie");
        assert_eq!(ch_b.of_pie_split_type, "pos");
        assert_eq!(ch_b.of_pie_split_pos, 2.0);
        assert_eq!(ch_b.of_pie_second_size, 75);
    }

    #[test]
    fn round42_ppt16_stock_chart_bu_blip_transitions_and_quad_arc_roundtrip() {
        let mut media = HashMap::new();
        let png_b64 = B64.encode([
            0x89u8, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48,
            0x44, 0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00,
            0x00, 0x1F, 0x15, 0xC4, 0x89, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x44, 0x41, 0x54, 0x78,
            0x9C, 0x63, 0xF8, 0xCF, 0xC0, 0xF0, 0x1F, 0x00, 0x05, 0x00, 0x01, 0xFF, 0x89, 0x99,
            0x3D, 0x1D, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
        ]);
        media.insert("bullet_dot.png".to_string(), png_b64);

        let deck = PptDeckModel {
            doc_title: "Round 42 PPT16 Parity".into(),
            slide_width_pt: 960.0,
            slide_height_pt: 540.0,
            media,
            slides: vec![
                PptSlide {
                    transition: "wheel".into(),
                    elements: vec![
                        PptElement {
                            id: "stk1".into(),
                            kind: "chart".into(),
                            x_pt: 36.0,
                            y_pt: 72.0,
                            w_pt: 480.0,
                            h_pt: 340.0,
                            chart: Some(PptChartData {
                                chart_type: "stock_ohlc".into(),
                                title: "HMS Share OHLC".into(),
                                categories: vec![
                                    "Mon".into(),
                                    "Tue".into(),
                                    "Wed".into(),
                                    "Thu".into(),
                                ],
                                series: vec![
                                    PptChartSeries {
                                        name: "Open".into(),
                                        values: vec![102.0, 108.0, 105.0, 114.0],
                                        ..Default::default()
                                    },
                                    PptChartSeries {
                                        name: "High".into(),
                                        values: vec![112.0, 115.0, 118.0, 124.0],
                                        ..Default::default()
                                    },
                                    PptChartSeries {
                                        name: "Low".into(),
                                        values: vec![98.0, 101.0, 100.0, 109.0],
                                        ..Default::default()
                                    },
                                    PptChartSeries {
                                        name: "Close".into(),
                                        values: vec![109.0, 104.0, 115.0, 121.0],
                                        ..Default::default()
                                    },
                                ],
                                ..Default::default()
                            }),
                            ..Default::default()
                        },
                        PptElement {
                            id: "pb1".into(),
                            kind: "textbox".into(),
                            x_pt: 540.0,
                            y_pt: 72.0,
                            w_pt: 380.0,
                            h_pt: 150.0,
                            text: "OHLC Stock Candle Verified\nCustom Picture Bullet Icon".into(),
                            list_kind: "bullet".into(),
                            bullet_image_name: "bullet_dot.png".into(),
                            font_size_pt: 16.0,
                            ..Default::default()
                        },
                        PptElement {
                            id: "qa1".into(),
                            kind: "freeform".into(),
                            x_pt: 540.0,
                            y_pt: 245.0,
                            w_pt: 360.0,
                            h_pt: 160.0,
                            fill_color: "#DBEAFE".into(),
                            stroke_color: "#185ABD".into(),
                            stroke_pt: 2.0,
                            custom_path: vec![
                                PptPathCmd {
                                    op: "M".into(),
                                    pts: vec![[0.05, 0.8]],
                                },
                                PptPathCmd {
                                    op: "Q".into(),
                                    pts: vec![[0.5, 0.05], [0.95, 0.8]],
                                },
                                PptPathCmd {
                                    op: "A".into(),
                                    pts: vec![[0.25, 0.2], [0.0, 180.0]],
                                },
                                PptPathCmd {
                                    op: "Z".into(),
                                    pts: vec![],
                                },
                            ],
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                },
                PptSlide {
                    transition: "zoom".into(),
                    transition_dir: "in".into(),
                    ..Default::default()
                },
                PptSlide {
                    transition: "morph".into(),
                    transition_duration_ms: 1200,
                    ..Default::default()
                },
            ],
            ..Default::default()
        };

        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        assert!(s1.contains(r#"<a:buBlip><a:blip r:embed="#), "s1={s1}");
        assert!(s1.contains(r#"<p:wheel spokes="4"/>"#), "s1={s1}");
        assert!(s1.contains("<a:quadBezTo>"), "s1={s1}");
        assert!(s1.contains("<a:arcTo "), "s1={s1}");

        let ch1 = read_zip_text(&mut zf, "ppt/charts/chart1.xml").unwrap();
        assert!(ch1.contains("<c:stockChart>"), "ch1={ch1}");
        assert!(ch1.contains("<c:hiLowLines/>"), "ch1={ch1}");
        assert!(
            ch1.contains(
                "<c:upDownBars><c:gapWidth val=\"150\"/><c:upBars/><c:downBars/></c:upDownBars>"
            ),
            "ch1={ch1}"
        );

        let s2 = read_zip_text(&mut zf, "ppt/slides/slide2.xml").unwrap();
        assert!(s2.contains(r#"<p:zoom dir="in"/>"#), "s2={s2}");

        let s3 = read_zip_text(&mut zf, "ppt/slides/slide3.xml").unwrap();
        assert!(s3.contains(r#"<p159:morph option="byObject"/>"#), "s3={s3}");

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.slides[0].transition, "wheel");
        let ch_b = back.slides[0].elements[0].chart.as_ref().unwrap();
        assert_eq!(ch_b.chart_type, "stock_ohlc");
        assert_eq!(ch_b.series.len(), 4);
        let pb_b = &back.slides[0].elements[1];
        assert_eq!(pb_b.bullet_image_name, "bullet_dot.png");
        let qa_b = &back.slides[0].elements[2];
        assert_eq!(qa_b.custom_path.len(), 4);
        assert_eq!(qa_b.custom_path[1].op, "Q");
        assert_eq!(qa_b.custom_path[2].op, "A");
        assert!((qa_b.custom_path[2].pts[1][1] - 180.0).abs() < 0.1);
        assert_eq!(back.slides[1].transition, "zoom");
        assert_eq!(back.slides[1].transition_dir, "in");
        assert_eq!(back.slides[2].transition, "morph");
        assert_eq!(back.slides[2].transition_duration_ms, 1200);
    }

    #[test]
    fn round43_ppt16_surface3d_blipfill_rich_anims_and_transitions_roundtrip() {
        let mut media = HashMap::new();
        media.insert(
            "r43_tex.png".to_string(),
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR42mP8z8AAAAMBAQAY3Y2wAAAAAElFTkSuQmCC".to_string(),
        );

        let deck = PptDeckModel {
            doc_title: "Round 43 Surface BlipFill RichAnim Transitions".into(),
            media,
            slides: vec![
                PptSlide {
                    transition: "blinds".into(),
                    elements: vec![
                        PptElement {
                            id: "surf1".into(),
                            kind: "chart".into(),
                            x_pt: 30.0,
                            y_pt: 40.0,
                            w_pt: 420.0,
                            h_pt: 280.0,
                            chart: Some(PptChartData {
                                chart_type: "surface3d".into(),
                                title: "Thermal Surface 3D".into(),
                                categories: vec![
                                    "X1".into(),
                                    "X2".into(),
                                    "X3".into(),
                                    "X4".into(),
                                ],
                                series: vec![
                                    PptChartSeries {
                                        name: "Row A".into(),
                                        values: vec![12.0, 28.0, 35.0, 22.0],
                                        ..Default::default()
                                    },
                                    PptChartSeries {
                                        name: "Row B".into(),
                                        values: vec![18.0, 42.0, 50.0, 31.0],
                                        ..Default::default()
                                    },
                                    PptChartSeries {
                                        name: "Row C".into(),
                                        values: vec![15.0, 30.0, 38.0, 25.0],
                                        ..Default::default()
                                    },
                                ],
                                ..Default::default()
                            }),
                            ..Default::default()
                        },
                        PptElement {
                            id: "picfill1".into(),
                            kind: "roundRect".into(),
                            x_pt: 480.0,
                            y_pt: 40.0,
                            w_pt: 180.0,
                            h_pt: 110.0,
                            text: "Picture Fill Shape".into(),
                            fill_image_name: "r43_tex.png".into(),
                            ..Default::default()
                        },
                        PptElement {
                            id: "anim_m".into(),
                            kind: "rect".into(),
                            x_pt: 480.0,
                            y_pt: 170.0,
                            w_pt: 140.0,
                            h_pt: 48.0,
                            fill_color: "#DBEAFE".into(),
                            text: "Motion".into(),
                            animation: "motion".into(),
                            animation_motion_path: "M 0 0 L 0.25 0.12 E".into(),
                            ..Default::default()
                        },
                        PptElement {
                            id: "anim_r".into(),
                            kind: "rect".into(),
                            x_pt: 480.0,
                            y_pt: 226.0,
                            w_pt: 140.0,
                            h_pt: 48.0,
                            fill_color: "#FEF3C7".into(),
                            text: "Spin".into(),
                            animation: "spin".into(),
                            animation_spin_deg: 360.0,
                            ..Default::default()
                        },
                        PptElement {
                            id: "anim_s".into(),
                            kind: "rect".into(),
                            x_pt: 480.0,
                            y_pt: 282.0,
                            w_pt: 140.0,
                            h_pt: 48.0,
                            fill_color: "#DCFCE7".into(),
                            text: "Scale".into(),
                            animation: "grow_shrink".into(),
                            animation_scale_pct: 150.0,
                            ..Default::default()
                        },
                        PptElement {
                            id: "anim_c".into(),
                            kind: "rect".into(),
                            x_pt: 480.0,
                            y_pt: 338.0,
                            w_pt: 140.0,
                            h_pt: 48.0,
                            fill_color: "#FCE7F3".into(),
                            text: "Color".into(),
                            animation: "fill_color".into(),
                            animation_color: "#E53935".into(),
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                },
                PptSlide {
                    transition: "checker".into(),
                    ..Default::default()
                },
                PptSlide {
                    transition: "dissolve".into(),
                    ..Default::default()
                },
                PptSlide {
                    transition: "vortex".into(),
                    ..Default::default()
                },
            ],
            ..Default::default()
        };

        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        assert!(s1.contains("<p:blinds/>"), "s1={s1}");
        assert!(
            s1.contains("<a:blipFill rotWithShape=\"1\"><a:blip r:embed="),
            "s1={s1}"
        );
        assert!(s1.contains("<p:animMotion "), "s1={s1}");
        assert!(s1.contains("<p:animRot by=\"21600000\">"), "s1={s1}");
        assert!(s1.contains("<p:animScale>"), "s1={s1}");
        assert!(s1.contains("<p:animClr "), "s1={s1}");

        let ch1 = read_zip_text(&mut zf, "ppt/charts/chart1.xml").unwrap();
        assert!(ch1.contains("<c:surface3DChart>"), "ch1={ch1}");
        assert!(ch1.contains("<c:wireframe val=\"0\"/>"), "ch1={ch1}");
        assert!(ch1.contains("<c:serAx>"), "ch1={ch1}");

        let s2 = read_zip_text(&mut zf, "ppt/slides/slide2.xml").unwrap();
        assert!(s2.contains("<p:checker/>"), "s2={s2}");
        let s3 = read_zip_text(&mut zf, "ppt/slides/slide3.xml").unwrap();
        assert!(s3.contains("<p:dissolve/>"), "s3={s3}");
        let s4 = read_zip_text(&mut zf, "ppt/slides/slide4.xml").unwrap();
        assert!(s4.contains("<p14:vortex dir=\"l\"/>"), "s4={s4}");

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.slides[0].transition, "blinds");
        assert_eq!(back.slides[1].transition, "checker");
        assert_eq!(back.slides[2].transition, "dissolve");
        assert_eq!(back.slides[3].transition, "vortex");
        assert_eq!(
            back.slides[0].elements[0]
                .chart
                .as_ref()
                .unwrap()
                .chart_type,
            "surface3d"
        );
        assert_eq!(back.slides[0].elements[1].fill_image_name, "r43_tex.png");
        assert_eq!(back.slides[0].elements[2].animation, "motion");
        assert_eq!(
            back.slides[0].elements[2].animation_motion_path,
            "M 0 0 L 0.25 0.12 E"
        );
        assert_eq!(back.slides[0].elements[3].animation, "spin");
        assert!((back.slides[0].elements[3].animation_spin_deg - 360.0).abs() < 0.1);
        assert_eq!(back.slides[0].elements[4].animation, "grow_shrink");
        assert!((back.slides[0].elements[4].animation_scale_pct - 150.0).abs() < 0.1);
        assert_eq!(back.slides[0].elements[5].animation, "fill_color");
        assert_eq!(back.slides[0].elements[5].animation_color, "#E53935");
    }

    #[test]
    fn round44_glued_connectors_callouts_action_buttons_cylinder3d_and_sound_roundtrip() {
        let mut media = HashMap::new();
        // Minimal valid 44-byte RIFF PCM WAV header + 4 sample bytes
        let wav_bytes: Vec<u8> = vec![
            b'R', b'I', b'F', b'F', 40, 0, 0, 0, b'W', b'A', b'V', b'E', b'f', b'm', b't', b' ',
            16, 0, 0, 0, 1, 0, 1, 0, 0x40, 0x1f, 0, 0, 0x80, 0x3e, 0, 0, 2, 0, 16, 0, b'd', b'a',
            b't', b'a', 4, 0, 0, 0, 0, 0, 0, 0,
        ];
        media.insert("r44_chime.wav".to_string(), B64.encode(&wav_bytes));

        let deck = PptDeckModel {
            slide_width_pt: 960.0,
            slide_height_pt: 540.0,
            media,
            slides: vec![PptSlide {
                transition: "fade".into(),
                transition_ms: 1000,
                transition_duration_ms: 1500,
                transition_sound_name: "r44_chime.wav".into(),
                elements: vec![
                    PptElement {
                        id: "node_in".into(),
                        kind: "roundRect".into(),
                        x_pt: 40.0,
                        y_pt: 60.0,
                        w_pt: 150.0,
                        h_pt: 70.0,
                        fill_color: "#185ABD".into(),
                        text: "Input".into(),
                        ..Default::default()
                    },
                    PptElement {
                        id: "node_out".into(),
                        kind: "roundRect".into(),
                        x_pt: 310.0,
                        y_pt: 150.0,
                        w_pt: 150.0,
                        h_pt: 70.0,
                        fill_color: "#10B981".into(),
                        text: "Output".into(),
                        ..Default::default()
                    },
                    PptElement {
                        id: "conn_1".into(),
                        kind: "connector_elbow".into(),
                        x_pt: 190.0,
                        y_pt: 95.0,
                        w_pt: 120.0,
                        h_pt: 90.0,
                        stroke_color: "#1E293B".into(),
                        stroke_pt: 2.0,
                        end_arrow: true,
                        start_conn_id: "node_in".into(),
                        start_conn_idx: 3,
                        end_conn_id: "node_out".into(),
                        end_conn_idx: 1,
                        ..Default::default()
                    },
                    PptElement {
                        id: "call_1".into(),
                        kind: "wedgeRoundRectCallout".into(),
                        x_pt: 40.0,
                        y_pt: 260.0,
                        w_pt: 180.0,
                        h_pt: 90.0,
                        fill_color: "#FEF3C7".into(),
                        text: "Wedge Callout".into(),
                        ..Default::default()
                    },
                    PptElement {
                        id: "call_2".into(),
                        kind: "cloudCallout".into(),
                        x_pt: 250.0,
                        y_pt: 260.0,
                        w_pt: 180.0,
                        h_pt: 90.0,
                        fill_color: "#DBEAFE".into(),
                        text: "Cloud Idea".into(),
                        ..Default::default()
                    },
                    PptElement {
                        id: "act_next".into(),
                        kind: "actionButtonForwardNext".into(),
                        x_pt: 40.0,
                        y_pt: 390.0,
                        w_pt: 90.0,
                        h_pt: 50.0,
                        fill_color: "#185ABD".into(),
                        text: "Next".into(),
                        ..Default::default()
                    },
                    PptElement {
                        id: "cht_cyl".into(),
                        kind: "chart".into(),
                        x_pt: 500.0,
                        y_pt: 50.0,
                        w_pt: 420.0,
                        h_pt: 320.0,
                        chart: Some(PptChartData {
                            chart_type: "bar".into(),
                            title: "3D Cylinder Revenue".into(),
                            categories: vec!["Q1".into(), "Q2".into(), "Q3".into(), "Q4".into()],
                            series: vec![PptChartSeries {
                                name: "2026".into(),
                                values: vec![42.0, 58.0, 67.0, 84.0],
                                color: "#185ABD".into(),
                                ..Default::default()
                            }],
                            view_3d: true,
                            bar_shape: "cylinder".into(),
                            gap_depth: 180,
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };

        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        assert!(zf.by_name("ppt/media/r44_chime.wav").is_ok());
        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        assert!(s1.contains(r#"<a:stCxn id="2" idx="3"/>"#), "s1={s1}");
        assert!(s1.contains(r#"<a:endCxn id="3" idx="1"/>"#), "s1={s1}");
        assert!(s1.contains(r#"prst="wedgeRoundRectCallout""#), "s1={s1}");
        assert!(s1.contains(r#"prst="cloudCallout""#), "s1={s1}");
        assert!(s1.contains(r#"prst="actionButtonForwardNext""#), "s1={s1}");
        assert!(
            s1.contains(r#"<p:sndAc><p:stSnd><p:snd r:embed="#),
            "s1={s1}"
        );
        let ch1 = read_zip_text(&mut zf, "ppt/charts/chart1.xml").unwrap();
        assert!(ch1.contains(r#"<c:gapDepth val="180"/>"#), "ch1={ch1}");
        assert!(ch1.contains(r#"<c:shape val="cylinder"/>"#), "ch1={ch1}");

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.slides[0].transition, "fade");
        assert_eq!(back.slides[0].transition_sound_name, "r44_chime.wav");
        assert!(back.media.contains_key("r44_chime.wav"));
        let conn = &back.slides[0].elements[2];
        assert_eq!(conn.kind, "connector_elbow");
        assert_eq!(conn.start_conn_id, back.slides[0].elements[0].id);
        assert_eq!(conn.start_conn_idx, 3);
        assert_eq!(conn.end_conn_id, back.slides[0].elements[1].id);
        assert_eq!(conn.end_conn_idx, 1);
        assert_eq!(back.slides[0].elements[3].kind, "wedgeRoundRectCallout");
        assert_eq!(back.slides[0].elements[4].kind, "cloudCallout");
        assert_eq!(back.slides[0].elements[5].kind, "actionButtonForwardNext");
        let ch_back = back.slides[0].elements[6].chart.as_ref().unwrap();
        assert_eq!(ch_back.bar_shape, "cylinder");
        assert_eq!(ch_back.gap_depth, 180);
    }

    #[test]
    fn round45_diagonal_table_borders_embedded_audio_guides_and_ofpie_cust_split_roundtrip() {
        let mut media = HashMap::new();
        media.insert(
            "r45_tone.wav".into(),
            B64.encode(b"RIFF\x24\x00\x00\x00WAVEfmt "),
        );
        let deck = PptDeckModel {
            doc_title: "Round 45 PowerPoint 16 Parity".into(),
            media,
            guides: vec![
                PptSlideGuide {
                    orient: "horz".into(),
                    pos_pt: 270.0,
                    color: "#699605".into(),
                },
                PptSlideGuide {
                    orient: "vert".into(),
                    pos_pt: 480.0,
                    color: "#BD5A18".into(),
                },
            ],
            slides: vec![PptSlide {
                elements: vec![
                    PptElement {
                        id: "tbl_diag".into(),
                        kind: "table".into(),
                        x_pt: 40.0,
                        y_pt: 50.0,
                        w_pt: 360.0,
                        h_pt: 150.0,
                        table_rows: vec![
                            vec!["Metric / Plan".into(), "Pro".into(), "Enterprise".into()],
                            vec!["Q1".into(), "92".into(), "98".into()],
                        ],
                        table_cell_styles: vec![
                            PptTableCellStyle {
                                row: 0,
                                col: 0,
                                diag_down_color: "#D83B01".into(),
                                diag_width_pt: 2.0,
                                ..Default::default()
                            },
                            PptTableCellStyle {
                                row: 1,
                                col: 2,
                                diag_up_color: "#185ABD".into(),
                                diag_width_pt: 1.5,
                                ..Default::default()
                            },
                        ],
                        ..Default::default()
                    },
                    PptElement {
                        id: "aud_narration".into(),
                        kind: "audio".into(),
                        x_pt: 40.0,
                        y_pt: 230.0,
                        w_pt: 72.0,
                        h_pt: 72.0,
                        audio_name: "r45_tone.wav".into(),
                        audio_volume_pct: 65,
                        audio_auto_play: false,
                        ..Default::default()
                    },
                    PptElement {
                        id: "cht_ofpie_cust".into(),
                        kind: "chart".into(),
                        x_pt: 440.0,
                        y_pt: 50.0,
                        w_pt: 460.0,
                        h_pt: 340.0,
                        chart: Some(PptChartData {
                            chart_type: "pie_of_pie".into(),
                            title: "Custom Split Revenue".into(),
                            categories: vec![
                                "Direct".into(),
                                "Partner".into(),
                                "Online".into(),
                                "Retail".into(),
                                "Other".into(),
                            ],
                            series: vec![PptChartSeries {
                                name: "Share".into(),
                                values: vec![45.0, 25.0, 14.0, 10.0, 6.0],
                                color: "#185ABD".into(),
                                ..Default::default()
                            }],
                            of_pie_split_type: "cust".into(),
                            of_pie_custom_split_pts: vec![2, 4],
                            of_pie_second_size: 75,
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };

        let bytes = write_pptx_bytes(&deck, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let pres = read_zip_text(&mut zf, "ppt/presentation.xml").unwrap();
        assert!(pres.contains(r#"<p15:sldGuideLst"#), "pres={pres}");
        assert!(pres.contains(r#"orient="horz" pos="2160""#), "pres={pres}");
        assert!(pres.contains(r#"val="699605""#), "pres={pres}");
        assert!(pres.contains(r#"pos="3840""#), "pres={pres}");
        assert!(pres.contains(r#"val="BD5A18""#), "pres={pres}");
        let s1 = read_zip_text(&mut zf, "ppt/slides/slide1.xml").unwrap();
        assert!(s1.contains(r#"<a:lnTlToBr w="25400""#), "s1={s1}");
        assert!(s1.contains(r#"val="D83B01""#), "s1={s1}");
        assert!(s1.contains(r#"<a:lnBlToTr w="19050""#), "s1={s1}");
        assert!(s1.contains(r#"<a:audioFile r:link="#), "s1={s1}");
        assert!(s1.contains(r#"<p14:media xmlns:p14="#), "s1={s1}");
        assert!(s1.contains(r#"<p:cMediaNode vol="65000">"#), "s1={s1}");
        assert!(s1.contains(r#"playFrom(0.0)"#), "s1={s1}");
        let ch1 = read_zip_text(&mut zf, "ppt/charts/chart1.xml").unwrap();
        assert!(ch1.contains(r#"<c:splitType val="cust"/>"#), "ch1={ch1}");
        assert!(
            ch1.contains(
                r#"<c:custSplit><c:secondPiePt val="2"/><c:secondPiePt val="4"/></c:custSplit>"#
            ),
            "ch1={ch1}"
        );

        let back = read_pptx_bytes(&bytes).unwrap();
        assert_eq!(back.guides.len(), 2);
        assert_eq!(back.guides[0].orient, "horz");
        assert!((back.guides[0].pos_pt - 270.0).abs() < 0.1);
        assert_eq!(back.guides[0].color, "#699605");
        assert_eq!(back.guides[1].orient, "vert");
        assert!((back.guides[1].pos_pt - 480.0).abs() < 0.1);
        assert_eq!(back.guides[1].color, "#BD5A18");
        let tbl = &back.slides[0].elements[0];
        assert!(tbl
            .table_cell_styles
            .iter()
            .any(|s| s.row == 0 && s.col == 0 && s.diag_down_color == "#D83B01"));
        assert!(tbl
            .table_cell_styles
            .iter()
            .any(|s| s.row == 1 && s.col == 2 && s.diag_up_color == "#185ABD"));
        let aud = &back.slides[0].elements[1];
        assert_eq!(aud.kind, "audio");
        assert_eq!(aud.audio_name, "r45_tone.wav");
        assert_eq!(aud.audio_volume_pct, 65);
        assert!(!aud.audio_auto_play);
        let ch_back = back.slides[0].elements[2].chart.as_ref().unwrap();
        assert_eq!(ch_back.of_pie_split_type, "cust");
        assert_eq!(ch_back.of_pie_custom_split_pts, vec![2, 4]);
    }
}
