use std::collections::HashMap;
use std::fmt;
use std::hash::{Hash, Hasher};

use serde::de::{self, Deserializer, Visitor};
use serde::{Deserialize, Serialize};

use super::GridError;

/// Canonicalize `-0.0` to `0.0` and return raw IEEE-754 bits for deterministic `Eq`/`Hash`.
#[inline]
fn canonical_f64_bits(v: f64) -> u64 {
    (if v == 0.0 { 0.0 } else { v }).to_bits()
}

/// Validates and normalizes an RGB color (`0x00_0000..=0xFF_FFFF`).
pub fn validate_rgb(rgb: u32) -> Result<u32, GridError> {
    if rgb > 0x00FF_FFFF {
        return Err(GridError::InvalidStyle(format!(
            "RGB color out of 24-bit range: {rgb:#X}"
        )));
    }
    Ok(rgb)
}

fn parse_rgb_str(s: &str) -> Result<u32, String> {
    let trimmed = s.trim();
    let hex = trimmed
        .strip_prefix('#')
        .or_else(|| trimmed.strip_prefix("0x"))
        .or_else(|| trimmed.strip_prefix("0X"))
        .unwrap_or(trimmed);
    if hex.len() != 6 || !hex.bytes().all(|b| b.is_ascii_hexdigit()) {
        return Err(format!("invalid RGB hex color '{s}'"));
    }
    u32::from_str_radix(hex, 16).map_err(|e| e.to_string())
}

fn deserialize_rgb_value<'de, D>(deserializer: D) -> Result<u32, D::Error>
where
    D: Deserializer<'de>,
{
    struct RgbVisitor;
    impl<'de> Visitor<'de> for RgbVisitor {
        type Value = u32;
        fn expecting(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
            f.write_str("a 24-bit integer or '#RRGGBB' hex string")
        }
        fn visit_u64<E: de::Error>(self, v: u64) -> Result<Self::Value, E> {
            let val = u32::try_from(v).map_err(|_| E::custom("RGB integer overflow"))?;
            validate_rgb(val).map_err(E::custom)
        }
        fn visit_i64<E: de::Error>(self, v: i64) -> Result<Self::Value, E> {
            if v < 0 {
                return Err(E::custom("RGB color cannot be negative"));
            }
            self.visit_u64(v as u64)
        }
        fn visit_str<E: de::Error>(self, v: &str) -> Result<Self::Value, E> {
            parse_rgb_str(v).map_err(E::custom)
        }
    }
    deserializer.deserialize_any(RgbVisitor)
}

#[derive(Debug, Clone, Copy)]
struct RgbInput(u32);

impl<'de> Deserialize<'de> for RgbInput {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        deserialize_rgb_value(deserializer).map(RgbInput)
    }
}

/// Deserializes `Option<Option<T>>` preserving distinction between omitted (`None`)
/// and explicit JSON `null` (`Some(None)`).
fn deserialize_double_option<'de, T, D>(deserializer: D) -> Result<Option<Option<T>>, D::Error>
where
    T: Deserialize<'de>,
    D: Deserializer<'de>,
{
    Option::<T>::deserialize(deserializer).map(Some)
}

fn deserialize_double_option_rgb<'de, D>(deserializer: D) -> Result<Option<Option<u32>>, D::Error>
where
    D: Deserializer<'de>,
{
    Option::<RgbInput>::deserialize(deserializer).map(|opt| Some(opt.map(|r| r.0)))
}

fn deserialize_opt_rgb<'de, D>(deserializer: D) -> Result<Option<u32>, D::Error>
where
    D: Deserializer<'de>,
{
    Option::<RgbInput>::deserialize(deserializer).map(|opt| opt.map(|r| r.0))
}

// Keep typelib_enum! / typelib_enum_with_default! as the macro builders for TypeLib enums.
macro_rules! typelib_enum {
    (
        $(#[$meta:meta])*
        pub enum $Name:ident (default = $DefaultVar:ident) {
            $(
                $Var:ident => ($Snake:literal, $TypeLibName:literal, $TypeLibVal:literal)
            ),+ $(,)?
        }
    ) => {
        typelib_enum_with_default! {
            $(#[$meta])*
            pub enum $Name (default = $DefaultVar) {
                $($Var => ($Snake, $TypeLibName, $TypeLibVal),)+
            }
        }

        impl<'de> serde::Deserialize<'de> for $Name {
            fn deserialize<D: serde::de::Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
                struct EnumVisitor;
                impl<'de> serde::de::Visitor<'de> for EnumVisitor {
                    type Value = $Name;
                    fn expecting(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
                        f.write_str(concat!(
                            "string name, TypeLib constant, or integer code for ",
                            stringify!($Name)
                        ))
                    }
                    fn visit_str<E: serde::de::Error>(self, v: &str) -> Result<Self::Value, E> {
                        $Name::parse_str(v).ok_or_else(|| {
                            E::custom(format!("unknown {} value '{v}'", stringify!($Name)))
                        })
                    }
                    fn visit_i64<E: serde::de::Error>(self, v: i64) -> Result<Self::Value, E> {
                        let code = i32::try_from(v).map_err(|_| E::custom("enum code overflow"))?;
                        $Name::from_typelib_i32(code).ok_or_else(|| {
                            E::custom(format!("unknown {} code {code}", stringify!($Name)))
                        })
                    }
                    fn visit_u64<E: serde::de::Error>(self, v: u64) -> Result<Self::Value, E> {
                        let code = i32::try_from(v).map_err(|_| E::custom("enum code overflow"))?;
                        $Name::from_typelib_i32(code).ok_or_else(|| {
                            E::custom(format!("unknown {} code {code}", stringify!($Name)))
                        })
                    }
                }
                deserializer.deserialize_any(EnumVisitor)
            }
        }
    };
}

// Keep Default impl explicit so default variant need not be first if needed.
macro_rules! typelib_enum_with_default {
    (
        $(#[$meta:meta])*
        pub enum $Name:ident (default = $DefaultVar:ident) {
            $(
                $Var:ident => ($Snake:literal, $TypeLibName:literal, $TypeLibVal:literal)
            ),+ $(,)?
        }
    ) => {
        $(#[$meta])*
        #[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
        pub enum $Name {
            $($Var,)+
        }

        impl Default for $Name {
            fn default() -> Self {
                Self::$DefaultVar
            }
        }

        impl $Name {
            pub const fn as_str(self) -> &'static str {
                match self {
                    $(Self::$Var => $Snake,)+
                }
            }

            pub const fn typelib_name(self) -> &'static str {
                match self {
                    $(Self::$Var => $TypeLibName,)+
                }
            }

            pub const fn to_typelib_i32(self) -> i32 {
                match self {
                    $(Self::$Var => $TypeLibVal,)+
                }
            }

            pub fn from_typelib_i32(code: i32) -> Option<Self> {
                match code {
                    $($TypeLibVal => Some(Self::$Var),)+
                    _ => None,
                }
            }

            pub fn parse_str(s: &str) -> Option<Self> {
                let norm = s.trim();
                $(
                    if norm.eq_ignore_ascii_case($Snake)
                        || norm.eq_ignore_ascii_case($TypeLibName)
                    {
                        return Some(Self::$Var);
                    }
                )+
                None
            }
        }

        impl serde::Serialize for $Name {
            fn serialize<S: serde::Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
                serializer.serialize_str(self.as_str())
            }
        }
    };
}

typelib_enum_with_default! {
    /// Font underline style matching Excel `XlUnderlineStyle`.
    pub enum UnderlineStyle (default = None) {
        None => ("none", "xlUnderlineStyleNone", -4142),
        Single => ("single", "xlUnderlineStyleSingle", 2),
        Double => ("double", "xlUnderlineStyleDouble", -4119),
        SingleAccounting => ("single_accounting", "xlUnderlineStyleSingleAccounting", 4),
        DoubleAccounting => ("double_accounting", "xlUnderlineStyleDoubleAccounting", 5),
    }
}

impl<'de> Deserialize<'de> for UnderlineStyle {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        struct UnderlineVisitor;
        impl<'de> Visitor<'de> for UnderlineVisitor {
            type Value = UnderlineStyle;
            fn expecting(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
                f.write_str("XlUnderlineStyle string, integer, or boolean")
            }
            fn visit_bool<E: de::Error>(self, v: bool) -> Result<Self::Value, E> {
                Ok(if v {
                    UnderlineStyle::Single
                } else {
                    UnderlineStyle::None
                })
            }
            fn visit_str<E: de::Error>(self, v: &str) -> Result<Self::Value, E> {
                UnderlineStyle::parse_str(v)
                    .ok_or_else(|| E::custom(format!("unknown UnderlineStyle '{v}'")))
            }
            fn visit_i64<E: de::Error>(self, v: i64) -> Result<Self::Value, E> {
                let code = i32::try_from(v).map_err(|_| E::custom("enum code overflow"))?;
                UnderlineStyle::from_typelib_i32(code)
                    .ok_or_else(|| E::custom(format!("unknown UnderlineStyle code {code}")))
            }
            fn visit_u64<E: de::Error>(self, v: u64) -> Result<Self::Value, E> {
                let code = i32::try_from(v).map_err(|_| E::custom("enum code overflow"))?;
                UnderlineStyle::from_typelib_i32(code)
                    .ok_or_else(|| E::custom(format!("unknown UnderlineStyle code {code}")))
            }
        }
        deserializer.deserialize_any(UnderlineVisitor)
    }
}

/// Vertical baseline alignment matching OOXML `vertAlign` (`superscript` / `subscript`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum FontVertAlign {
    #[default]
    None,
    Superscript,
    Subscript,
}

impl FontVertAlign {
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::None => "none",
            Self::Superscript => "superscript",
            Self::Subscript => "subscript",
        }
    }

    pub fn parse_str(s: &str) -> Option<Self> {
        match s.trim().to_ascii_lowercase().as_str() {
            "" | "none" | "baseline" => Some(Self::None),
            "superscript" => Some(Self::Superscript),
            "subscript" => Some(Self::Subscript),
            _ => None,
        }
    }
}

/// Font theme scheme matching OOXML `<scheme val="none|major|minor"/>`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum FontScheme {
    #[default]
    None,
    Major,
    Minor,
}

impl FontScheme {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::None => "none",
            Self::Major => "major",
            Self::Minor => "minor",
        }
    }

    pub fn parse_ooxml(s: &str) -> Option<Self> {
        match s.trim().to_ascii_lowercase().as_str() {
            "none" => Some(Self::None),
            "major" => Some(Self::Major),
            "minor" => Some(Self::Minor),
            _ => None,
        }
    }
}

// Keep macro `define_typelib_enum` unused warning clean by removing it; use `typelib_enum!` for the rest.
typelib_enum! {
    /// Cell fill pattern matching Excel `XlPattern`.
    pub enum FillPattern (default = None) {
        None => ("none", "xlPatternNone", -4142),
        Solid => ("solid", "xlPatternSolid", 1),
        Gray75 => ("gray75", "xlPatternGray75", -4126),
        Gray50 => ("gray50", "xlPatternGray50", -4125),
        Gray25 => ("gray25", "xlPatternGray25", -4124),
        Gray16 => ("gray16", "xlPatternGray16", 17),
        Gray8 => ("gray8", "xlPatternGray8", 18),
        Horizontal => ("horizontal", "xlPatternHorizontal", -4128),
        Vertical => ("vertical", "xlPatternVertical", -4166),
        Down => ("down", "xlPatternDown", -4121),
        Up => ("up", "xlPatternUp", -4162),
        Checker => ("checker", "xlPatternChecker", 9),
        SemiGray75 => ("semi_gray75", "xlPatternSemiGray75", 10),
        LightHorizontal => ("light_horizontal", "xlPatternLightHorizontal", 11),
        LightVertical => ("light_vertical", "xlPatternLightVertical", 12),
        LightDown => ("light_down", "xlPatternLightDown", 13),
        LightUp => ("light_up", "xlPatternLightUp", 14),
        Grid => ("grid", "xlPatternGrid", 15),
        CrissCross => ("criss_cross", "xlPatternCrissCross", 16),
        Automatic => ("automatic", "xlPatternAutomatic", -4105),
        LinearGradient => ("linear_gradient", "xlPatternLinearGradient", 4000),
        RectangularGradient => ("rectangular_gradient", "xlPatternRectangularGradient", 4001),
    }
}

typelib_enum! {
    /// Cell border index matching Excel `XlBordersIndex`.
    pub enum XlBordersIndex (default = EdgeLeft) {
        DiagonalDown => ("diagonal_down", "xlDiagonalDown", 5),
        DiagonalUp => ("diagonal_up", "xlDiagonalUp", 6),
        EdgeLeft => ("left", "xlEdgeLeft", 7),
        EdgeTop => ("top", "xlEdgeTop", 8),
        EdgeBottom => ("bottom", "xlEdgeBottom", 9),
        EdgeRight => ("right", "xlEdgeRight", 10),
        InsideVertical => ("inside_vertical", "xlInsideVertical", 11),
        InsideHorizontal => ("inside_horizontal", "xlInsideHorizontal", 12),
    }
}

impl XlBordersIndex {
    pub const fn to_xl(self) -> i32 {
        self.to_typelib_i32()
    }

    pub fn from_xl(code: i32) -> Option<Self> {
        Self::from_typelib_i32(code)
    }
}

typelib_enum! {
    /// Cell border line style matching Excel `XlLineStyle`.
    pub enum BorderLineStyle (default = None) {
        None => ("none", "xlLineStyleNone", -4142),
        Continuous => ("continuous", "xlContinuous", 1),
        Dash => ("dash", "xlDash", -4115),
        Dot => ("dot", "xlDot", -4118),
        Double => ("double", "xlDouble", -4119),
        DashDot => ("dash_dot", "xlDashDot", 4),
        DashDotDot => ("dash_dot_dot", "xlDashDotDot", 5),
        SlantDashDot => ("slant_dash_dot", "xlSlantDashDot", 13),
    }
}

typelib_enum! {
    /// Cell border line weight matching Excel `XlBorderWeight`.
    pub enum BorderWeight (default = Thin) {
        Hairline => ("hairline", "xlHairline", 1),
        Thin => ("thin", "xlThin", 2),
        Medium => ("medium", "xlMedium", -4138),
        Thick => ("thick", "xlThick", 4),
    }
}

typelib_enum! {
    /// Horizontal cell alignment matching Excel `XlHAlign`.
    pub enum HorizontalAlign (default = General) {
        General => ("general", "xlHAlignGeneral", 1),
        Left => ("left", "xlHAlignLeft", -4131),
        Center => ("center", "xlHAlignCenter", -4108),
        Right => ("right", "xlHAlignRight", -4152),
        Fill => ("fill", "xlHAlignFill", 5),
        Justify => ("justify", "xlHAlignJustify", -4130),
        CenterAcrossSelection => ("center_across_selection", "xlHAlignCenterAcrossSelection", 7),
        Distributed => ("distributed", "xlHAlignDistributed", -4117),
    }
}

typelib_enum! {
    /// Vertical cell alignment matching Excel `XlVAlign`.
    pub enum VerticalAlign (default = Bottom) {
        Top => ("top", "xlVAlignTop", -4160),
        Center => ("center", "xlVAlignCenter", -4108),
        Bottom => ("bottom", "xlVAlignBottom", -4107),
        Justify => ("justify", "xlVAlignJustify", -4130),
        Distributed => ("distributed", "xlVAlignDistributed", -4117),
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct FontStyle {
    pub name: String,
    pub size: f64,
    pub bold: bool,
    pub italic: bool,
    pub underline: UnderlineStyle,
    pub strikethrough: bool,
    #[serde(default)]
    pub vert_align: FontVertAlign,
    pub color_rgb: Option<u32>,
    /// Excel 16 `<font><outline/></font>` (`Font.OutlineFont`).
    #[serde(default)]
    pub outline: bool,
    /// Excel 16 `<font><shadow/></font>` (`Font.Shadow`).
    #[serde(default)]
    pub shadow: bool,
    /// Excel 16 `<font><family val="N"/></font>`.
    #[serde(default)]
    pub family: Option<u8>,
    /// Excel 16 `<font><charset val="N"/></font>`.
    #[serde(default)]
    pub charset: Option<u8>,
    /// Excel 16 `<font><scheme val="major|minor|none"/></font>`.
    #[serde(default)]
    pub scheme: Option<FontScheme>,
}

impl Default for FontStyle {
    fn default() -> Self {
        Self {
            name: "Calibri".to_string(),
            size: 11.0,
            bold: false,
            italic: false,
            underline: UnderlineStyle::None,
            strikethrough: false,
            vert_align: FontVertAlign::None,
            color_rgb: None,
            outline: false,
            shadow: false,
            family: None,
            charset: None,
            scheme: None,
        }
    }
}

impl PartialEq for FontStyle {
    fn eq(&self, other: &Self) -> bool {
        self.name == other.name
            && canonical_f64_bits(self.size) == canonical_f64_bits(other.size)
            && self.bold == other.bold
            && self.italic == other.italic
            && self.underline == other.underline
            && self.strikethrough == other.strikethrough
            && self.vert_align == other.vert_align
            && self.color_rgb == other.color_rgb
            && self.outline == other.outline
            && self.shadow == other.shadow
            && self.family == other.family
            && self.charset == other.charset
            && self.scheme == other.scheme
    }
}

impl Eq for FontStyle {}

impl Hash for FontStyle {
    fn hash<H: Hasher>(&self, state: &mut H) {
        self.name.hash(state);
        canonical_f64_bits(self.size).hash(state);
        self.bold.hash(state);
        self.italic.hash(state);
        self.underline.hash(state);
        self.strikethrough.hash(state);
        self.vert_align.hash(state);
        self.color_rgb.hash(state);
        self.outline.hash(state);
        self.shadow.hash(state);
        self.family.hash(state);
        self.charset.hash(state);
        self.scheme.hash(state);
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Hash, Default, Serialize, Deserialize)]
pub struct FillStyle {
    pub pattern: FillPattern,
    pub fg_rgb: Option<u32>,
    pub bg_rgb: Option<u32>,
    #[serde(default)]
    pub gradient_degree: u16,
}

impl FillStyle {
    pub fn canonicalize(&mut self) {
        if self.pattern == FillPattern::None {
            self.fg_rgb = None;
            self.bg_rgb = None;
            self.gradient_degree = 0;
        } else if !matches!(
            self.pattern,
            FillPattern::LinearGradient | FillPattern::RectangularGradient
        ) {
            self.gradient_degree = 0;
        } else {
            self.gradient_degree %= 360;
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default, Serialize, Deserialize)]
pub struct BorderEdge {
    pub line_style: BorderLineStyle,
    pub weight: BorderWeight,
    pub color_rgb: Option<u32>,
}

impl BorderEdge {
    pub fn canonicalize(&mut self) {
        if self.line_style == BorderLineStyle::None {
            self.weight = BorderWeight::Thin;
            self.color_rgb = None;
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default, Serialize, Deserialize)]
pub struct BordersStyle {
    pub left: BorderEdge,
    pub right: BorderEdge,
    pub top: BorderEdge,
    pub bottom: BorderEdge,
    pub diagonal_down: BorderEdge,
    pub diagonal_up: BorderEdge,
}

impl BordersStyle {
    pub fn canonicalize(&mut self) {
        self.left.canonicalize();
        self.right.canonicalize();
        self.top.canonicalize();
        self.bottom.canonicalize();
        self.diagonal_down.canonicalize();
        self.diagonal_up.canonicalize();
    }

    pub fn get(&self, index: XlBordersIndex) -> Option<&BorderEdge> {
        match index {
            XlBordersIndex::EdgeLeft => Some(&self.left),
            XlBordersIndex::EdgeRight => Some(&self.right),
            XlBordersIndex::EdgeTop => Some(&self.top),
            XlBordersIndex::EdgeBottom => Some(&self.bottom),
            XlBordersIndex::DiagonalDown => Some(&self.diagonal_down),
            XlBordersIndex::DiagonalUp => Some(&self.diagonal_up),
            XlBordersIndex::InsideVertical | XlBordersIndex::InsideHorizontal => None,
        }
    }

    pub fn get_mut(&mut self, index: XlBordersIndex) -> Option<&mut BorderEdge> {
        match index {
            XlBordersIndex::EdgeLeft => Some(&mut self.left),
            XlBordersIndex::EdgeRight => Some(&mut self.right),
            XlBordersIndex::EdgeTop => Some(&mut self.top),
            XlBordersIndex::EdgeBottom => Some(&mut self.bottom),
            XlBordersIndex::DiagonalDown => Some(&mut self.diagonal_down),
            XlBordersIndex::DiagonalUp => Some(&mut self.diagonal_up),
            XlBordersIndex::InsideVertical | XlBordersIndex::InsideHorizontal => None,
        }
    }

    pub fn set(&mut self, index: XlBordersIndex, mut edge: BorderEdge) -> bool {
        edge.canonicalize();
        if let Some(slot) = self.get_mut(index) {
            *slot = edge;
            true
        } else {
            false
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default, Serialize, Deserialize)]
pub struct AlignmentStyle {
    pub horizontal: HorizontalAlign,
    pub vertical: VerticalAlign,
    pub wrap_text: bool,
    pub shrink_to_fit: bool,
    pub indent: u8,
    pub text_rotation: i16,
    /// Excel 16 `alignment/@readingOrder`: `0` = context, `1` = LTR (`-5003`), `2` = RTL (`-5004`).
    #[serde(default)]
    pub reading_order: u8,
    /// Excel 16 `alignment/@justifyLastLine`: East Asian / distributed last-line justification.
    #[serde(default)]
    pub justify_last_line: bool,
}

/// Cell protection flags matching Excel Format Cells -> Protection (`locked=true, hidden=false` default).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
pub struct ProtectionStyle {
    pub locked: bool,
    pub hidden: bool,
}

impl Default for ProtectionStyle {
    fn default() -> Self {
        Self {
            locked: true,
            hidden: false,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Hash, Serialize, Deserialize)]
pub struct CellStyle {
    pub font: FontStyle,
    pub fill: FillStyle,
    pub borders: BordersStyle,
    pub alignment: AlignmentStyle,
    pub num_format: String,
    #[serde(default)]
    pub protection: ProtectionStyle,
    /// Excel 16 `<xf quotePrefix="1"/>` (`Range.PrefixCharacter == "'"`).
    #[serde(default)]
    pub quote_prefix: bool,
    /// Excel 16 named cell style link (`<cellStyles><cellStyle name="..." xfId="K"/>`, `<cellXfs><xf xfId="K"/>`).
    #[serde(default)]
    pub named_style: Option<String>,
}

impl Default for CellStyle {
    fn default() -> Self {
        Self {
            font: FontStyle::default(),
            fill: FillStyle::default(),
            borders: BordersStyle::default(),
            alignment: AlignmentStyle::default(),
            num_format: "General".to_string(),
            protection: ProtectionStyle::default(),
            quote_prefix: false,
            named_style: None,
        }
    }
}

impl CellStyle {
    pub fn canonicalize(&mut self) {
        if self.num_format.is_empty() {
            self.num_format = "General".to_string();
        }
        self.fill.canonicalize();
        self.borders.canonicalize();
    }
}

#[derive(Debug, Clone, PartialEq, Default, Serialize, Deserialize)]
pub struct FontPatch {
    pub name: Option<String>,
    pub size: Option<f64>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<UnderlineStyle>,
    pub strikethrough: Option<bool>,
    #[serde(default)]
    pub vert_align: Option<FontVertAlign>,
    #[serde(default)]
    pub superscript: Option<bool>,
    #[serde(default)]
    pub subscript: Option<bool>,
    #[serde(default, deserialize_with = "deserialize_double_option_rgb")]
    pub color_rgb: Option<Option<u32>>,
    #[serde(default)]
    pub outline: Option<bool>,
    #[serde(default)]
    pub shadow: Option<bool>,
    #[serde(default, deserialize_with = "deserialize_double_option")]
    pub family: Option<Option<u8>>,
    #[serde(default, deserialize_with = "deserialize_double_option")]
    pub charset: Option<Option<u8>>,
    #[serde(default, deserialize_with = "deserialize_double_option")]
    pub scheme: Option<Option<FontScheme>>,
}

#[derive(Debug, Clone, PartialEq, Default, Serialize, Deserialize)]
pub struct FillPatch {
    pub pattern: Option<FillPattern>,
    #[serde(default, deserialize_with = "deserialize_double_option_rgb")]
    pub fg_rgb: Option<Option<u32>>,
    #[serde(default, deserialize_with = "deserialize_double_option_rgb")]
    pub bg_rgb: Option<Option<u32>>,
    #[serde(default)]
    pub gradient_degree: Option<u16>,
}

#[derive(Debug, Clone, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct BorderEdgePatch {
    pub line_style: Option<BorderLineStyle>,
    pub weight: Option<BorderWeight>,
    #[serde(default, deserialize_with = "deserialize_double_option_rgb")]
    pub color_rgb: Option<Option<u32>>,
}

#[derive(Debug, Clone, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct BordersPatch {
    #[serde(default, deserialize_with = "deserialize_double_option")]
    pub left: Option<Option<BorderEdgePatch>>,
    #[serde(default, deserialize_with = "deserialize_double_option")]
    pub right: Option<Option<BorderEdgePatch>>,
    #[serde(default, deserialize_with = "deserialize_double_option")]
    pub top: Option<Option<BorderEdgePatch>>,
    #[serde(default, deserialize_with = "deserialize_double_option")]
    pub bottom: Option<Option<BorderEdgePatch>>,
    #[serde(default, deserialize_with = "deserialize_double_option")]
    pub diagonal_down: Option<Option<BorderEdgePatch>>,
    #[serde(default, deserialize_with = "deserialize_double_option")]
    pub diagonal_up: Option<Option<BorderEdgePatch>>,
}

#[derive(Debug, Clone, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct AlignmentPatch {
    pub horizontal: Option<HorizontalAlign>,
    pub vertical: Option<VerticalAlign>,
    pub wrap_text: Option<bool>,
    pub shrink_to_fit: Option<bool>,
    pub indent: Option<u8>,
    pub text_rotation: Option<i16>,
    #[serde(default)]
    pub reading_order: Option<u8>,
    #[serde(default)]
    pub justify_last_line: Option<bool>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct ProtectionPatch {
    pub locked: Option<bool>,
    pub hidden: Option<bool>,
}

/// Partial JSON patch applied onto an existing `CellStyle`.
#[derive(Debug, Clone, PartialEq, Default, Serialize, Deserialize)]
pub struct StylePatch {
    #[serde(default, deserialize_with = "deserialize_double_option")]
    pub font: Option<Option<FontPatch>>,
    #[serde(default, deserialize_with = "deserialize_double_option")]
    pub fill: Option<Option<FillPatch>>,
    #[serde(default, deserialize_with = "deserialize_double_option")]
    pub borders: Option<Option<BordersPatch>>,
    #[serde(default, deserialize_with = "deserialize_double_option")]
    pub alignment: Option<Option<AlignmentPatch>>,
    #[serde(default, deserialize_with = "deserialize_double_option")]
    pub num_format: Option<Option<String>>,
    #[serde(default, deserialize_with = "deserialize_double_option")]
    pub protection: Option<Option<ProtectionPatch>>,
    #[serde(default)]
    pub quote_prefix: Option<bool>,
    #[serde(default, deserialize_with = "deserialize_double_option")]
    pub named_style: Option<Option<String>>,
}

impl StylePatch {
    pub fn from_json(json: &str) -> Result<Self, GridError> {
        let patch: Self = serde_json::from_str(json)
            .map_err(|e| GridError::InvalidStyle(format!("invalid style JSON: {e}")))?;
        patch.validate()?;
        Ok(patch)
    }

    pub fn validate(&self) -> Result<(), GridError> {
        if let Some(Some(font)) = &self.font {
            if let Some(name) = &font.name {
                if name.trim().is_empty() {
                    return Err(GridError::InvalidStyle(
                        "font name cannot be empty".to_string(),
                    ));
                }
            }
            if let Some(size) = font.size {
                if !size.is_finite() || size < 1.0 || size > 409.0 {
                    return Err(GridError::InvalidStyle(format!(
                        "font size {size} out of Excel bounds (1..=409)"
                    )));
                }
            }
            if let Some(Some(rgb)) = font.color_rgb {
                validate_rgb(rgb)?;
            }
        }
        if let Some(Some(fill)) = &self.fill {
            if let Some(Some(rgb)) = fill.fg_rgb {
                validate_rgb(rgb)?;
            }
            if let Some(Some(rgb)) = fill.bg_rgb {
                validate_rgb(rgb)?;
            }
        }
        if let Some(Some(borders)) = &self.borders {
            for edge_opt in [
                &borders.left,
                &borders.right,
                &borders.top,
                &borders.bottom,
                &borders.diagonal_down,
                &borders.diagonal_up,
            ] {
                if let Some(Some(edge)) = edge_opt {
                    if let Some(Some(rgb)) = edge.color_rgb {
                        validate_rgb(rgb)?;
                    }
                }
            }
        }
        if let Some(Some(align)) = &self.alignment {
            if let Some(rot) = align.text_rotation {
                if !((-90..=90).contains(&rot) || rot == 255) {
                    return Err(GridError::InvalidStyle(format!(
                        "text_rotation {rot} must be -90..=90 or 255"
                    )));
                }
            }
            if let Some(ro) = align.reading_order {
                if ro > 2 {
                    return Err(GridError::InvalidStyle(format!(
                        "reading_order {ro} must be 0 (context), 1 (LTR), or 2 (RTL)"
                    )));
                }
            }
        }
        if let Some(Some(fmt)) = &self.num_format {
            if !fmt.is_empty() {
                crate::format::parser::parse_format(fmt).map_err(|e| {
                    GridError::InvalidStyle(format!("invalid num_format '{fmt}': {e}"))
                })?;
            }
        }
        Ok(())
    }

    pub fn apply_to(&self, base: &CellStyle) -> Result<CellStyle, GridError> {
        self.validate()?;
        let mut next = base.clone();

        match &self.font {
            Some(None) => next.font = FontStyle::default(),
            Some(Some(fp)) => {
                if let Some(name) = &fp.name {
                    next.font.name = name.trim().to_string();
                }
                if let Some(size) = fp.size {
                    next.font.size = size;
                }
                if let Some(bold) = fp.bold {
                    next.font.bold = bold;
                }
                if let Some(italic) = fp.italic {
                    next.font.italic = italic;
                }
                if let Some(underline) = fp.underline {
                    next.font.underline = underline;
                }
                if let Some(strikethrough) = fp.strikethrough {
                    next.font.strikethrough = strikethrough;
                }
                if let Some(va) = fp.vert_align {
                    next.font.vert_align = va;
                } else if fp.superscript == Some(true) {
                    next.font.vert_align = FontVertAlign::Superscript;
                } else if fp.subscript == Some(true) {
                    next.font.vert_align = FontVertAlign::Subscript;
                } else {
                    if fp.superscript == Some(false)
                        && next.font.vert_align == FontVertAlign::Superscript
                    {
                        next.font.vert_align = FontVertAlign::None;
                    }
                    if fp.subscript == Some(false)
                        && next.font.vert_align == FontVertAlign::Subscript
                    {
                        next.font.vert_align = FontVertAlign::None;
                    }
                }
                if let Some(color_opt) = fp.color_rgb {
                    next.font.color_rgb = color_opt;
                }
                if let Some(outline) = fp.outline {
                    next.font.outline = outline;
                }
                if let Some(shadow) = fp.shadow {
                    next.font.shadow = shadow;
                }
                if let Some(fam) = fp.family {
                    next.font.family = fam;
                }
                if let Some(cs) = fp.charset {
                    next.font.charset = cs;
                }
                if let Some(sch) = fp.scheme {
                    next.font.scheme = sch;
                }
            }
            None => {}
        }

        match &self.fill {
            Some(None) => next.fill = FillStyle::default(),
            Some(Some(fl)) => {
                if let Some(pat) = fl.pattern {
                    next.fill.pattern = pat;
                } else if fl.fg_rgb.is_some_and(|c| c.is_some())
                    && next.fill.pattern == FillPattern::None
                {
                    next.fill.pattern = FillPattern::Solid;
                }
                if let Some(fg) = fl.fg_rgb {
                    next.fill.fg_rgb = fg;
                }
                if let Some(bg) = fl.bg_rgb {
                    next.fill.bg_rgb = bg;
                }
                if let Some(deg) = fl.gradient_degree {
                    next.fill.gradient_degree = deg % 360;
                }
            }
            None => {}
        }

        match &self.borders {
            Some(None) => next.borders = BordersStyle::default(),
            Some(Some(bp)) => {
                apply_edge_patch(&mut next.borders.left, &bp.left);
                apply_edge_patch(&mut next.borders.right, &bp.right);
                apply_edge_patch(&mut next.borders.top, &bp.top);
                apply_edge_patch(&mut next.borders.bottom, &bp.bottom);
                apply_edge_patch(&mut next.borders.diagonal_down, &bp.diagonal_down);
                apply_edge_patch(&mut next.borders.diagonal_up, &bp.diagonal_up);
            }
            None => {}
        }

        match &self.alignment {
            Some(None) => next.alignment = AlignmentStyle::default(),
            Some(Some(ap)) => {
                if let Some(h) = ap.horizontal {
                    next.alignment.horizontal = h;
                }
                if let Some(v) = ap.vertical {
                    next.alignment.vertical = v;
                }
                if let Some(w) = ap.wrap_text {
                    next.alignment.wrap_text = w;
                }
                if let Some(s) = ap.shrink_to_fit {
                    next.alignment.shrink_to_fit = s;
                }
                if let Some(i) = ap.indent {
                    next.alignment.indent = i;
                }
                if let Some(r) = ap.text_rotation {
                    next.alignment.text_rotation = r;
                }
                if let Some(ro) = ap.reading_order {
                    next.alignment.reading_order = ro;
                }
                if let Some(jl) = ap.justify_last_line {
                    next.alignment.justify_last_line = jl;
                }
            }
            None => {}
        }

        match &self.num_format {
            Some(None) => next.num_format = "General".to_string(),
            Some(Some(fmt)) => next.num_format = fmt.clone(),
            None => {}
        }

        match &self.protection {
            Some(None) => next.protection = ProtectionStyle::default(),
            Some(Some(pp)) => {
                if let Some(l) = pp.locked {
                    next.protection.locked = l;
                }
                if let Some(h) = pp.hidden {
                    next.protection.hidden = h;
                }
            }
            None => {}
        }

        if let Some(qp) = self.quote_prefix {
            next.quote_prefix = qp;
        }
        if let Some(ns_opt) = &self.named_style {
            next.named_style = ns_opt
                .as_ref()
                .map(|s| s.trim().to_string())
                .filter(|s| !s.is_empty());
        }

        next.canonicalize();
        Ok(next)
    }
}

fn apply_edge_patch(target: &mut BorderEdge, patch_opt: &Option<Option<BorderEdgePatch>>) {
    match patch_opt {
        Some(None) => *target = BorderEdge::default(),
        Some(Some(ep)) => {
            if let Some(ls) = ep.line_style {
                target.line_style = ls;
            } else if target.line_style == BorderLineStyle::None
                && (ep.weight.is_some() || ep.color_rgb.is_some_and(|c| c.is_some()))
            {
                target.line_style = BorderLineStyle::Continuous;
            }
            if let Some(w) = ep.weight {
                target.weight = w;
            }
            if let Some(c) = ep.color_rgb {
                target.color_rgb = c;
            }
        }
        None => {}
    }
}

/// Structurally deduplicated workbook style table (`style_id == 0` is the Normal style).
#[derive(Debug, Clone)]
pub struct StyleTable {
    styles: Vec<CellStyle>,
    index: HashMap<CellStyle, u32>,
}

impl Default for StyleTable {
    fn default() -> Self {
        Self::new()
    }
}

impl StyleTable {
    pub fn new() -> Self {
        let default_style = CellStyle::default();
        let mut index = HashMap::new();
        index.insert(default_style.clone(), 0);
        Self {
            styles: vec![default_style],
            index,
        }
    }

    /// Makes `style` the Normal style of a workbook being read and returns its id.
    ///
    /// Cells without a style of their own, new sheets and saved files all use style 0, so that is
    /// where it belongs. One with a fill or borders stays apart: those are not drawn for style 0.
    pub(crate) fn set_normal(&mut self, mut style: CellStyle) -> u32 {
        style.canonicalize();
        let plain = CellStyle::default();
        if self.styles.len() > 1 || style.fill != plain.fill || style.borders != plain.borders {
            return self.intern(style);
        }
        self.index.clear();
        self.index.insert(style.clone(), 0);
        self.styles[0] = style;
        0
    }

    pub fn intern(&mut self, mut style: CellStyle) -> u32 {
        style.canonicalize();
        if let Some(&id) = self.index.get(&style) {
            return id;
        }
        let id = self.styles.len() as u32;
        self.styles.push(style.clone());
        self.index.insert(style, id);
        id
    }

    pub fn get(&self, id: u32) -> &CellStyle {
        self.styles.get(id as usize).unwrap_or(&self.styles[0])
    }

    pub fn try_get(&self, id: u32) -> Option<&CellStyle> {
        self.styles.get(id as usize)
    }

    pub fn get_json(&self, id: u32) -> String {
        serde_json::to_string(self.get(id)).expect("CellStyle serialization cannot fail")
    }

    pub fn try_get_json(&self, id: u32) -> Option<String> {
        self.try_get(id)
            .map(|s| serde_json::to_string(s).expect("CellStyle serialization cannot fail"))
    }

    pub fn len(&self) -> usize {
        self.styles.len()
    }

    pub fn is_empty(&self) -> bool {
        self.styles.is_empty()
    }
}

/// Differential font overrides stored inside a `DxfStyle`.
#[derive(Debug, Clone, Default, PartialEq, Eq, Hash, Serialize, Deserialize)]
pub struct DxfFont {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub name: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bold: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub italic: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub underline: Option<UnderlineStyle>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub strikethrough: Option<bool>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_opt_rgb"
    )]
    pub color_rgb: Option<u32>,
}

impl DxfFont {
    pub fn is_empty(&self) -> bool {
        self.name.is_none()
            && self.bold.is_none()
            && self.italic.is_none()
            && self.underline.is_none()
            && self.strikethrough.is_none()
            && self.color_rgb.is_none()
    }
}

/// Differential fill overrides stored inside a `DxfStyle`.
#[derive(Debug, Clone, Default, PartialEq, Eq, Hash, Serialize, Deserialize)]
pub struct DxfFill {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub pattern: Option<FillPattern>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_opt_rgb"
    )]
    pub fg_rgb: Option<u32>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_opt_rgb"
    )]
    pub bg_rgb: Option<u32>,
}

impl DxfFill {
    pub fn is_empty(&self) -> bool {
        self.pattern.is_none() && self.fg_rgb.is_none() && self.bg_rgb.is_none()
    }

    pub fn canonicalize(&mut self) {
        if self.pattern == Some(FillPattern::None) {
            self.fg_rgb = None;
            self.bg_rgb = None;
        }
    }
}

/// Differential border edge override stored inside `DxfBorders`.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash, Serialize, Deserialize)]
pub struct DxfBorderEdge {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub line_style: Option<BorderLineStyle>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub weight: Option<BorderWeight>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "deserialize_opt_rgb"
    )]
    pub color_rgb: Option<u32>,
}

impl DxfBorderEdge {
    pub fn is_empty(&self) -> bool {
        self.line_style.is_none() && self.weight.is_none() && self.color_rgb.is_none()
    }

    pub fn canonicalize(&mut self) {
        if self.line_style == Some(BorderLineStyle::None) {
            self.weight = None;
            self.color_rgb = None;
        }
    }
}

/// Differential border edge overrides stored inside a `DxfStyle`.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash, Serialize, Deserialize)]
pub struct DxfBorders {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub left: Option<DxfBorderEdge>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub right: Option<DxfBorderEdge>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub top: Option<DxfBorderEdge>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bottom: Option<DxfBorderEdge>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub diagonal_down: Option<DxfBorderEdge>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub diagonal_up: Option<DxfBorderEdge>,
}

impl DxfBorders {
    pub fn is_empty(&self) -> bool {
        self.left.is_none()
            && self.right.is_none()
            && self.top.is_none()
            && self.bottom.is_none()
            && self.diagonal_down.is_none()
            && self.diagonal_up.is_none()
    }

    pub fn canonicalize(&mut self) {
        for slot in [
            &mut self.left,
            &mut self.right,
            &mut self.top,
            &mut self.bottom,
            &mut self.diagonal_down,
            &mut self.diagonal_up,
        ] {
            if let Some(edge) = slot {
                edge.canonicalize();
                if edge.is_empty() {
                    *slot = None;
                }
            }
        }
    }
}

/// Differential formatting record (`<dxf>`) used by Conditional Formatting and color filters.
#[derive(Debug, Clone, Default, PartialEq, Eq, Hash, Serialize, Deserialize)]
pub struct DxfStyle {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font: Option<DxfFont>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub fill: Option<DxfFill>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub borders: Option<DxfBorders>,
    #[serde(default, alias = "num_format", skip_serializing_if = "Option::is_none")]
    pub num_fmt: Option<String>,
}

impl DxfStyle {
    pub fn from_json(json: &str) -> Result<Self, GridError> {
        let mut style: Self = serde_json::from_str(json)
            .map_err(|e| GridError::InvalidStyle(format!("invalid DXF style JSON: {e}")))?;
        style.canonicalize();
        style.validate()?;
        Ok(style)
    }

    pub fn canonicalize(&mut self) {
        if let Some(font) = &mut self.font {
            if let Some(name) = &mut font.name {
                let trimmed = name.trim();
                if trimmed.is_empty() {
                    font.name = None;
                } else {
                    *name = trimmed.to_string();
                }
            }
            if font.is_empty() {
                self.font = None;
            }
        }
        if let Some(fill) = &mut self.fill {
            fill.canonicalize();
            if fill.is_empty() {
                self.fill = None;
            }
        }
        if let Some(borders) = &mut self.borders {
            borders.canonicalize();
            if borders.is_empty() {
                self.borders = None;
            }
        }
        if let Some(fmt) = &self.num_fmt {
            if fmt.is_empty() {
                self.num_fmt = None;
            }
        }
    }

    pub fn validate(&self) -> Result<(), GridError> {
        if let Some(font) = &self.font {
            if let Some(rgb) = font.color_rgb {
                validate_rgb(rgb)?;
            }
        }
        if let Some(fill) = &self.fill {
            if let Some(rgb) = fill.fg_rgb {
                validate_rgb(rgb)?;
            }
            if let Some(rgb) = fill.bg_rgb {
                validate_rgb(rgb)?;
            }
        }
        if let Some(borders) = &self.borders {
            for edge in [
                borders.left,
                borders.right,
                borders.top,
                borders.bottom,
                borders.diagonal_down,
                borders.diagonal_up,
            ]
            .into_iter()
            .flatten()
            {
                if let Some(rgb) = edge.color_rgb {
                    validate_rgb(rgb)?;
                }
            }
        }
        if let Some(fmt) = &self.num_fmt {
            if !fmt.is_empty() {
                crate::format::parser::parse_format(fmt).map_err(|e| {
                    GridError::InvalidStyle(format!("invalid num_fmt '{fmt}': {e}"))
                })?;
            }
        }
        Ok(())
    }

    pub fn is_empty(&self) -> bool {
        self.font.is_none()
            && self.fill.is_none()
            && self.borders.is_none()
            && self.num_fmt.is_none()
    }

    pub fn effective_fill_rgb(&self) -> Option<u32> {
        let fill = self.fill.as_ref()?;
        if fill.pattern == Some(FillPattern::None) {
            return None;
        }
        fill.fg_rgb.or(fill.bg_rgb)
    }

    pub fn effective_font_color_rgb(&self) -> Option<u32> {
        self.font.as_ref().and_then(|f| f.color_rgb)
    }
}

/// Structurally deduplicated workbook differential style table (`<dxfs>`).
#[derive(Debug, Clone, Default)]
pub struct DxfTable {
    entries: Vec<DxfStyle>,
    index: HashMap<DxfStyle, u32>,
}

impl DxfTable {
    pub fn new() -> Self {
        Self::default()
    }

    pub fn intern(&mut self, mut style: DxfStyle) -> u32 {
        style.canonicalize();
        if let Some(&id) = self.index.get(&style) {
            return id;
        }
        let id = self.entries.len() as u32;
        self.entries.push(style.clone());
        self.index.insert(style, id);
        id
    }

    pub fn get(&self, id: u32) -> Option<&DxfStyle> {
        self.entries.get(id as usize)
    }

    pub fn entries(&self) -> &[DxfStyle] {
        &self.entries
    }

    pub fn len(&self) -> usize {
        self.entries.len()
    }

    pub fn is_empty(&self) -> bool {
        self.entries.is_empty()
    }
}
