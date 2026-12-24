//! Rust WordprocessingML (.docx / .dotx), RTF & legacy .doc CFB engine for HMS-WERD.

use base64::engine::general_purpose::STANDARD as B64;
use base64::Engine;
use quick_xml::events::Event;
use serde::{Deserialize, Serialize};
use std::collections::{BTreeMap, HashMap};
use std::fs::{self, File};
use std::io::{Cursor, Read, Write};
use std::path::Path;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

use crate::word_styles;
use crate::xml_util::{media_types, parse_attr, Reader};

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct WordRun {
    pub text: String,
    #[serde(default)]
    pub bold: bool,
    #[serde(default)]
    pub italic: bool,
    #[serde(default)]
    pub underline: bool,
    /// Optional Word 16 underline style: "", "single", "double", "dotted", "dashed", "wave" (<w:u w:val="..."/>)
    #[serde(default)]
    pub underline_style: String,
    /// Word 16 Underline Color hex (e.g. "#FF0000" -> <w:u w:val="..." w:color="FF0000"/>)
    #[serde(default)]
    pub underline_color: String,
    #[serde(default)]
    pub strike: bool,
    #[serde(default)]
    pub superscript: bool,
    #[serde(default)]
    pub subscript: bool,
    /// All-caps display formatting (<w:caps/>) without mutating underlying text
    #[serde(default)]
    pub all_caps: bool,
    /// Small-caps display formatting (<w:smallCaps/>) without mutating underlying text
    #[serde(default)]
    pub small_caps: bool,
    /// Double strikethrough (<w:dstrike/>)
    #[serde(default)]
    pub double_strike: bool,
    /// Character spacing / tracking in twips (<w:spacing w:val="..."/> inside <w:rPr>; 20 = +1pt)
    #[serde(default)]
    pub char_spacing_twips: i32,
    #[serde(default)]
    pub font_family: String,
    #[serde(default)]
    pub font_size_pt: f64,
    #[serde(default)]
    pub color: String,
    #[serde(default)]
    pub highlight: String,
    /// Optional run-level RGB background shading hex (e.g. "#E0F2FE" -> <w:shd w:fill="E0F2FE"/> inside <w:rPr>)
    #[serde(default)]
    pub shading: String,
    /// "", "ins", or "del" for Track Changes
    #[serde(default)]
    pub revision: String,
    /// Word 16 Track Changes author (`<w:ins w:author="..."/>` / `<w:del w:author="..."/>`)
    #[serde(default)]
    pub revision_author: String,
    /// Word 16 Track Changes ISO-8601 UTC timestamp (`<w:ins w:date="..."/>` / `<w:del w:date="..."/>`)
    #[serde(default)]
    pub revision_date: String,
    /// Word 16 Index Entry field text (`XE "Main:Sub"` -> `<w:fldChar begin/> + <w:instrText> XE "..." </w:instrText> + <w:fldChar end/>`)
    #[serde(default)]
    pub index_entry_xe: String,
    /// Word 16 Native Symbol Run font (`<w:sym w:font="Wingdings" w:char="F0FC"/>`)
    #[serde(default)]
    pub symbol_font: String,
    /// Word 16 Native Symbol Run hex codepoint (`w:char="F0FC"`)
    #[serde(default)]
    pub symbol_char: String,
    /// Word 16 Track Changes Move Range link name (`<w:moveFromRangeStart w:name="..."/>` / `<w:moveToRangeStart w:name="..."/>`)
    #[serde(default)]
    pub move_group_name: String,
    /// Word 16 Positional Alignment Tab alignment: "", "left", "center", "right" (`<w:ptab w:alignment="..."/>`)
    #[serde(default)]
    pub ptab_alignment: String,
    /// Word 16 Positional Alignment Tab relative base: "margin" (default) or "indent"
    #[serde(default)]
    pub ptab_relative_to: String,
    /// Word 16 Positional Alignment Tab leader: "none", "dot", "hyphen", "underscore"
    #[serde(default)]
    pub ptab_leader: String,
    /// Word 16 Non-Breaking Hyphen (`<w:noBreakHyphen/>`) emitted before run text
    #[serde(default)]
    pub no_break_hyphen: bool,
    /// Optional embedded media filename key when this run embeds an inline image
    #[serde(default)]
    pub image_name: String,
    #[serde(default)]
    pub image_width_px: u32,
    #[serde(default)]
    pub image_height_px: u32,
    /// Optional external hyperlink URL or internal `#BookmarkName` anchor
    #[serde(default)]
    pub hyperlink: String,
    /// Optional Word 16 Hyperlink ScreenTip (`w:tooltip="..."` on `<w:hyperlink>`)
    #[serde(default)]
    pub hyperlink_tooltip: String,
    /// Optional Word 16 Cross-Reference target bookmark (`REF <target> \h`)
    #[serde(default)]
    pub ref_target: String,
    /// Word 16 Hidden Text formatting (<w:vanish/> inside <w:rPr>)
    #[serde(default)]
    pub hidden: bool,
    /// Word 16 Run Proofing Language tag (e.g. "vi-VN", "en-US" -> <w:lang w:val="..."/>)
    #[serde(default)]
    pub lang: String,
    /// Word 16 Text Shadow effect (<w:shadow/> inside <w:rPr>)
    #[serde(default)]
    pub shadow: bool,
    /// Word 16 Text Outline effect (<w:outline/> inside <w:rPr>)
    #[serde(default)]
    pub outline: bool,
    /// Word 16 Raised/Lowered character baseline offset in half-points (<w:position w:val="..."/>; +8 = +4pt raised)
    #[serde(default)]
    pub position_half_pt: i32,
    /// Word 16 Character Width Scaling percent (50..=200 -> <w:w w:val="..."/>; 0/100 = default)
    #[serde(default)]
    pub scale_pct: u32,
    /// Word 16 Emboss text effect (<w:emboss/> inside <w:rPr>)
    #[serde(default)]
    pub emboss: bool,
    /// Word 16 Imprint / Engrave text effect (<w:imprint/> inside <w:rPr>)
    #[serde(default)]
    pub imprint: bool,
    /// Word 16 Character Font Kerning threshold in half-points (<w:kern w:val="24"/> = 12pt; 0 = off)
    #[serde(default)]
    pub kern_half_pt: u32,
    /// Word 16 Run Emphasis Mark: "", "dot", "comma", "circle", "underDot" (<w:em w:val="..."/>)
    #[serde(default)]
    pub emphasis_mark: String,
    /// Word 16 Character Border hex color (e.g. "#1F4E79" -> <w:bdr w:val="..." w:sz="..." w:space="0" w:color="..."/>)
    #[serde(default)]
    pub char_border_color: String,
    /// Word 16 Character Border style: "", "single", "double", "dashed", "dotted"
    #[serde(default)]
    pub char_border_style: String,
    /// Word 16 Character Border width in eighths of a point (e.g. 6 = 0.75pt; 0 = default 6)
    #[serde(default)]
    pub char_border_sz: u32,
    /// Word 16 Run-level Right-to-Left / BiDi text flag (<w:rtl/> inside <w:rPr>)
    #[serde(default)]
    pub rtl: bool,
    /// Word 16 Cross-Reference Page Number field target bookmark (`PAGEREF <target> \h`)
    #[serde(default)]
    pub pageref_target: String,
    /// Word 16 Dynamic Document Field kind (`""`, `"NUMWORDS"`, `"NUMCHARS"`, `"AUTHOR"`, `"TITLE"`)
    #[serde(default)]
    pub doc_field: String,
    /// Word 16 Fit Text width in twips (`<w:fitText w:val="..." w:id="..."/>`; 0 = off, e.g. 1440 = 72pt = 1 inch)
    #[serde(default)]
    pub fit_text_twips: u32,
    /// Word 16 Hide text in Web Layout view (`<w:webHidden/>` inside `<w:rPr>`)
    #[serde(default)]
    pub web_hidden: bool,
    /// Word 16 Skip spelling and grammar proofing for this run (`<w:noProof/>` inside `<w:rPr>`)
    #[serde(default)]
    pub no_proof: bool,
    /// Word 16 Combine Characters East Asian layout (`<w:eastAsianLayout w:combine="1" w:combineBrackets="..."/>`: "", "none", "round", "square", "angle", "curly")
    #[serde(default)]
    pub east_asian_combine_brackets: String,
    /// Word 16 Special Hidden Paragraph Mark / Run (`<w:specVanish/>` inside `<w:rPr>`)
    #[serde(default)]
    pub spec_vanish: bool,
    /// Word 16 Animated Text Effect (`<w:effect w:val="shimmer|sparkleText|blinkBackground|antsRed|lasVegasLights|marchingBlackAnts"/>`)
    #[serde(default)]
    pub text_anim_effect: String,
    /// Word 16 OpenType Ligatures (`<w14:ligatures w14:val="..."/>`: "", "none", "standard", "contextual", "historical", "discretional", "all", ...)
    #[serde(default)]
    pub ligatures: String,
    /// Word 16 OpenType Number Form (`<w14:numForm w14:val="default|lining|oldStyle"/>`)
    #[serde(default)]
    pub num_form: String,
    /// Word 16 OpenType Number Spacing (`<w14:numSpacing w14:val="default|proportional|tabular"/>`)
    #[serde(default)]
    pub num_spacing: String,
    /// Word 16 OpenType Stylistic Set 1..=20 (`<w14:stylisticSets><w14:styleSet w14:id="N"/></w14:stylisticSets>`; 0 = off)
    #[serde(default)]
    pub stylistic_set: u8,
    /// Word 16 w14 Text Glow color hex (`<w14:glow w14:rad="..."><w14:srgbClr w14:val="..."/></w14:glow>`)
    #[serde(default)]
    pub glow_color: String,
    /// Word 16 w14 Text Glow radius in points (e.g. 8.0 -> 101600 EMU)
    #[serde(default)]
    pub glow_radius_pt: f64,
    /// Word 16 w14 Text Outline color hex (`<w14:textOutline w14:w="..."><w14:solidFill><w14:srgbClr w14:val="..."/></w14:solidFill>...</w14:textOutline>`)
    #[serde(default)]
    pub text_outline_color: String,
    /// Word 16 w14 Text Outline line width in points (e.g. 1.25 -> 15875 EMU)
    #[serde(default)]
    pub text_outline_pt: f64,
    /// Word 16 w14 Text Drop Shadow (`<w14:shadow ...><w14:srgbClr w14:val="000000"/></w14:shadow>`)
    #[serde(default)]
    pub text_shadow_w14: bool,
    /// Word 16 Complex-Script Font (`<w:rFonts ... w:cs="..."/>`)
    #[serde(default)]
    pub font_cs: String,
    /// Word 16 Complex-Script Bold (`<w:bCs/>`)
    #[serde(default)]
    pub bold_cs: bool,
    /// Word 16 Complex-Script Italic (`<w:iCs/>`)
    #[serde(default)]
    pub italic_cs: bool,
    /// Word 16 w14 Text Reflection (`<w14:reflection .../>`)
    #[serde(default)]
    pub reflection: bool,
    /// Word 16 w14 Reflection blur radius in points (default 0.5pt = 6350 EMU)
    #[serde(default)]
    pub reflection_blur_pt: f64,
    /// Word 16 w14 Reflection distance in points (default 0.0pt = 0 EMU)
    #[serde(default)]
    pub reflection_distance_pt: f64,
    /// Word 16 w14 Reflection start opacity percent 1..=100 (default 55 -> stA="55000")
    #[serde(default)]
    pub reflection_alpha_pct: u32,
    /// Word 16 w14 Gradient Text Fill start hex color (`<w14:textFill><w14:gradFill>...`)
    #[serde(default)]
    pub text_fill_gradient_start: String,
    /// Word 16 w14 Gradient Text Fill end hex color
    #[serde(default)]
    pub text_fill_gradient_end: String,
    /// Word 16 w14 Gradient Text Fill linear angle in degrees (default 90.0 -> 5400000)
    #[serde(default)]
    pub text_fill_gradient_angle_deg: f64,
    /// Word 16 OpenType Contextual Alternates (`<w14:cntxtAlts/>`)
    #[serde(default)]
    pub contextual_alternates: bool,
    /// Word 16 East Asian Horizontal-in-Vertical (`<w:eastAsianLayout w:vert="1"/>`)
    #[serde(default)]
    pub east_asian_vert: bool,
    /// Word 16 East Asian Combined Characters flag (`<w:eastAsianLayout w:combine="1"/>`)
    #[serde(default)]
    pub east_asian_combine: bool,
    /// Word 16 Character Style Reference (`<w:rStyle w:val="..."/>` inside `<w:rPr>`)
    #[serde(default)]
    pub char_style_id: String,
    /// Word 16 Phonetic Guide / Ruby Annotation text (`<w:ruby><w:rt>...`)
    #[serde(default)]
    pub ruby_text: String,
    /// Word 16 Ruby alignment: "", "center", "distributeLetter", "distributeSpace", "left", "right"
    #[serde(default)]
    pub ruby_align: String,
    /// Word 16 Ruby phonetic text size in half-points (default 10 = 5pt)
    #[serde(default)]
    pub ruby_hps: u32,
    /// Word 16 Legacy Form Field type (`""`, `"text"`, `"checkbox"`, `"dropdown"`) -> `<w:fldChar><w:ffData>`
    #[serde(default)]
    pub form_field_type: String,
    /// Word 16 Legacy Form Field bookmark/field name (`<w:name w:val="..."/>`)
    #[serde(default)]
    pub form_field_name: String,
    /// Word 16 Legacy Form Field default text (for `"text"`) or selected option index (for `"dropdown"`)
    #[serde(default)]
    pub form_field_default: String,
    /// Word 16 Legacy Form Field checkbox checked state (`<w:checkBox><w:checked/></w:checkBox>`)
    #[serde(default)]
    pub form_field_checked: bool,
    /// Word 16 Legacy Form Field dropdown list options (`<w:ddList><w:listEntry w:val="..."/>`)
    #[serde(default)]
    pub form_field_options: Vec<String>,
    /// Word 16 Explicit Run Break type: `""`, `"column"` (`<w:br w:type="column"/>`), `"textWrapping_all"` (`<w:br w:type="textWrapping" w:clear="all"/>`)
    #[serde(default)]
    pub break_type: String,
    /// Word 16 Optional Soft Hyphen (`<w:softHyphen/>`) emitted before run text
    #[serde(default)]
    pub soft_hyphen: bool,
    /// Word 16 Tracked Formatting Revision author (`<w:rPrChange w:author="..." w:date="..."><w:rPr/></w:rPrChange>`)
    #[serde(default)]
    pub rpr_change_author: String,
    /// Word 16 Tracked Formatting Revision ISO-8601 UTC timestamp
    #[serde(default)]
    pub rpr_change_date: String,
}

/// Word 16 Paragraph Tab Stop (`<w:tab w:val="left|center|right|decimal|bar" [w:leader="..."] w:pos="TWIPS"/>`).
#[derive(Debug, Clone, Serialize, Deserialize, Default, PartialEq, Eq)]
pub struct WordTabStop {
    #[serde(default)]
    pub pos_twips: u32,
    #[serde(default)]
    pub align: String,
    #[serde(default)]
    pub leader: String,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct WordParagraph {
    #[serde(default)]
    pub style_id: String,
    #[serde(default)]
    pub align: String,
    #[serde(default)]
    pub list_kind: String, // "", "bullet", "numbered"
    /// Multi-level list nesting level 0..=3 (<w:ilvl w:val="..."/>)
    #[serde(default)]
    pub list_level: u8,
    /// Optional Word 16 Caption sequence category: "", "Figure", "Table", "Equation" (emits SEQ field)
    #[serde(default)]
    pub caption_kind: String,
    #[serde(default)]
    pub page_break_before: bool,
    /// Left indentation in twips (1 inch = 1440 twips; 0 = default)
    #[serde(default)]
    pub indent_twips: u32,
    /// First-line indentation in twips (e.g. 720 = 0.5 inch; 0 = none)
    #[serde(default)]
    pub first_line_twips: u32,
    /// Hanging indentation in twips (e.g. 720 = 0.5 inch; 0 = none; <w:ind w:hanging="..."/>)
    #[serde(default)]
    pub hanging_twips: u32,
    /// Right indentation in twips (e.g. 720 = 0.5 inch; 0 = none; <w:ind w:right="..."/>)
    #[serde(default)]
    pub right_indent_twips: u32,
    /// Proportional line spacing in percent (100 = 1.0x, 115 = 1.15x, 150 = 1.5x; 0 = default)
    #[serde(default)]
    pub line_spacing_pct: u32,
    /// Exact line spacing in twips (<w:spacing w:line="..." w:lineRule="exact"/>; 0 = off)
    #[serde(default)]
    pub line_spacing_exact_twips: u32,
    /// Minimum "At Least" line spacing in twips (<w:spacing w:line="..." w:lineRule="atLeast"/>; 0 = off)
    #[serde(default)]
    pub line_spacing_at_least_twips: u32,
    /// Space before paragraph in twips (1 pt = 20 twips; 0 = default)
    #[serde(default)]
    pub space_before_twips: u32,
    /// Space after paragraph in twips (1 pt = 20 twips; 0 = default)
    #[serde(default)]
    pub space_after_twips: u32,
    /// Word 16 Automatic Spacing Before (<w:spacing w:beforeAutospacing="1"/>)
    #[serde(default)]
    pub space_before_auto: bool,
    /// Word 16 Automatic Spacing After (<w:spacing w:afterAutospacing="1"/>)
    #[serde(default)]
    pub space_after_auto: bool,
    /// Keep paragraph together with the next paragraph (<w:keepNext/>)
    #[serde(default)]
    pub keep_with_next: bool,
    /// Keep all lines of this paragraph together on one page (<w:keepLines/>)
    #[serde(default)]
    pub keep_lines_together: bool,
    /// Optional paragraph background shading hex (e.g. "#EFF6FF") via <w:shd>
    #[serde(default)]
    pub shading: String,
    /// Optional paragraph border hex color (e.g. "#185ABD") via <w:pBdr>
    #[serde(default)]
    pub border_color: String,
    /// Optional Word 16 paragraph border line style: "", "single", "double", "dashed", "dotted"
    #[serde(default)]
    pub border_style: String,
    /// When true with non-empty border_color, emits bottom divider rule only (<w:pBdr><w:bottom .../></w:pBdr>)
    #[serde(default)]
    pub border_bottom_only: bool,
    /// Word 16 Paragraph Between-Border (<w:pBdr><w:between .../></w:pBdr>)
    #[serde(default)]
    pub border_between: bool,
    /// Word 16 Paragraph Bar-Border (<w:pBdr><w:bar .../></w:pBdr>)
    #[serde(default)]
    pub border_bar: bool,
    /// Word 16 Paragraph Shading Pattern (<w:shd w:val="pct15|pct25|diagStripe|horzStripe|vertStripe|..."/>)
    #[serde(default)]
    pub shading_pattern: String,
    /// Word 16 Paragraph Shading Pattern Foreground Color hex (<w:shd ... w:color="185ABD"/>)
    #[serde(default)]
    pub shading_pattern_color: String,
    /// Optional Word bookmark name on this paragraph via <w:bookmarkStart>/<w:bookmarkEnd>
    #[serde(default)]
    pub bookmark: String,
    /// Optional right-aligned tab stop position in twips (e.g. 9000 = 6.25 in; <w:tabs><w:tab w:val="right" .../></w:tabs>)
    #[serde(default)]
    pub right_tab_pos_twips: u32,
    /// Optional tab leader style: "", "dot", "hyphen", "underscore"
    #[serde(default)]
    pub right_tab_leader: String,
    /// Word 16 Multi-Tab Stops (`<w:tabs><w:tab w:val="left|center|right|decimal|bar" w:leader="..." w:pos="..."/></w:tabs>`)
    #[serde(default)]
    pub tab_stops: Vec<WordTabStop>,
    /// Word 16 Drop Cap lines (0 = off, 2..=4 emits <w:framePr w:dropCap="drop" w:lines="N"/>)
    #[serde(default)]
    pub drop_cap_lines: u8,
    /// Widow/Orphan control (<w:widowControl/>)
    #[serde(default)]
    pub widow_control: bool,
    /// Automatic Table of Contents OOXML field (<w:instrText> TOC \o "1-3" \h \z \u </w:instrText>)
    #[serde(default)]
    pub is_toc: bool,
    /// Word 16 Automatic Index Table field (<w:instrText> INDEX \c "2" \z "1033" </w:instrText>)
    #[serde(default)]
    pub is_index: bool,
    /// Word 16 Mid-Document Section Break closing the section at this paragraph ("", "nextPage", "continuous", "evenPage", "oddPage" -> `<w:pPr><w:sectPr>`)
    #[serde(default)]
    pub section_break: String,
    /// Word 16 Mid-Document Section orientation for the section closed by this paragraph (`w:orient="landscape"`)
    #[serde(default)]
    pub section_landscape: bool,
    /// Word 16 Mid-Document Section column count for the section closed by this paragraph (0/1 = single column)
    #[serde(default)]
    pub section_columns: u32,
    /// Word 16 Mid-Document Section page width in twips (0 = derive from landscape/default)
    #[serde(default)]
    pub section_width_twips: u32,
    /// Word 16 Mid-Document Section page height in twips (0 = derive from landscape/default)
    #[serde(default)]
    pub section_height_twips: u32,
    /// Margins of the section that ends here: top, right, bottom, left. Empty = as in the document
    #[serde(default)]
    pub section_margins_twips: Vec<u32>,
    /// Native Word 16 OMML equation expression (emits <m:oMathPara><m:oMath>...</m:oMath></m:oMathPara>)
    #[serde(default)]
    pub equation_omml: String,
    /// Word 16 Paragraph Outline Level 1..=9 (0 = Body Text; N emits 0-based <w:outlineLvl w:val="N-1"/>)
    #[serde(default)]
    pub outline_level: u8,
    /// Word 16 Right-to-Left / Bidirectional paragraph direction (<w:bidi/> inside <w:pPr>)
    #[serde(default)]
    pub rtl: bool,
    /// Word 16 Suppress line numbers for this paragraph (<w:suppressLineNumbers/>)
    #[serde(default)]
    pub suppress_line_numbers: bool,
    /// Word 16 Suppress automatic hyphenation for this paragraph (<w:suppressAutoHyphens/>)
    #[serde(default)]
    pub suppress_auto_hyphens: bool,
    /// Word 16 Mirror left/right indents on facing pages (<w:mirrorIndents/>)
    #[serde(default)]
    pub mirror_indents: bool,
    /// Word 16 Don't add space between paragraphs of the same style (<w:contextualSpacing/>)
    #[serde(default)]
    pub contextual_spacing: bool,
    /// Word 16 Content Control (<w:sdt>) kind: "", "text", "dropdown", "combobox", "date", "checkbox"
    #[serde(default)]
    pub sdt_kind: String,
    /// Word 16 Checkbox Content Control checked state (<w14:checkbox><w14:checked w14:val="1"/></w14:checkbox>)
    #[serde(default)]
    pub sdt_checked: bool,
    /// Word 16 Content Control display title (<w:alias w:val="..."/>)
    #[serde(default)]
    pub sdt_alias: String,
    /// Word 16 Content Control programmatic tag (<w:tag w:val="..."/>)
    #[serde(default)]
    pub sdt_tag: String,
    /// Word 16 Disable snap-to-document-grid (<w:snapToGrid w:val="0"/>)
    #[serde(default)]
    pub disable_grid_snap: bool,
    /// Word 16 Drop-Down List Content Control items (<w:dropDownList><w:listItem .../></w:dropDownList>)
    #[serde(default)]
    pub sdt_items: Vec<String>,
    /// Word 16 Date Picker Content Control format string (e.g. "yyyy-MM-dd")
    #[serde(default)]
    pub sdt_date_format: String,
    /// Word 16 Asian Typography Vertical Text Alignment: "", "top", "center", "baseline", "bottom", "auto" (`<w:textAlignment w:val="..."/>`)
    #[serde(default)]
    pub text_alignment: String,
    /// Word 16 Disable East Asian line-break rules (`<w:kinsoku w:val="0"/>`)
    #[serde(default)]
    pub disable_kinsoku: bool,
    /// Word 16 Allow Latin text to wrap in the middle of a word (`<w:wordWrap w:val="0"/>`)
    #[serde(default)]
    pub disable_word_wrap: bool,
    /// Word 16 Disable allowing punctuation to overflow margin (`<w:overflowPunct w:val="0"/>`)
    #[serde(default)]
    pub disable_overflow_punct: bool,
    /// Word 16 Disable automatic spacing between East Asian and Latin text (`<w:autoSpaceDE w:val="0"/>`)
    #[serde(default)]
    pub disable_auto_space_de: bool,
    /// Word 16 Disable automatic spacing between East Asian text and numbers (`<w:autoSpaceDN w:val="0"/>`)
    #[serde(default)]
    pub disable_auto_space_dn: bool,
    /// Word 16 Disable automatically adjusting right indent when document grid is defined (`<w:adjustRightInd w:val="0"/>`)
    #[serde(default)]
    pub disable_adjust_right_ind: bool,
    /// Word 16 Compress punctuation at start of line (`<w:topLinePunct/>`)
    #[serde(default)]
    pub top_line_punct: bool,
    /// Word 16 Range Editing Permission group (`<w:permStart w:id="..." w:edGrp="everyone|editors|contributors|owners|current"/>`)
    #[serde(default)]
    pub editable_region_group: String,
    /// Word 16 Content Control Custom XML Data Binding XPath (`<w:dataBinding w:xpath="..."/>`)
    #[serde(default)]
    pub sdt_binding_xpath: String,
    /// Word 16 Content Control Custom XML Data Binding namespace prefix mappings (`w:prefixMappings="..."`)
    #[serde(default)]
    pub sdt_binding_prefix: String,
    /// Word 16 Content Control Custom XML Data Binding storeItemID GUID (`w:storeItemID="{...}"`)
    #[serde(default)]
    pub sdt_binding_store_id: String,
    /// Word 16 Content Control Lock mode: "", "sdtLocked", "contentLocked", "sdtContentLocked", "unlocked" (`<w:lock w:val="..."/>`)
    #[serde(default)]
    pub sdt_lock: String,
    /// Word 16 Content Control Placeholder glossary docPart name (`<w:placeholder><w:docPart w:val="..."/></w:placeholder>`)
    #[serde(default)]
    pub sdt_placeholder_doc_part: String,
    /// Word 16 Content Control currently showing placeholder text (`<w:showingPlcHdr/>`)
    #[serde(default)]
    pub sdt_showing_placeholder: bool,
    /// Word 16 Content Control Accent Color hex (`<w15:color w:val="185ABD"/>`)
    #[serde(default)]
    pub sdt_color: String,
    /// Word 16 Content Control Visual Appearance: "", "boundingBox", "tags", "hidden" (`<w15:appearance w15:val="..."/>`)
    #[serde(default)]
    pub sdt_appearance: String,
    /// Word 16 Tracked Paragraph Property Revision author (`<w:pPrChange w:author="..." w:date="..."><w:pPr/></w:pPrChange>`)
    #[serde(default)]
    pub ppr_change_author: String,
    /// Word 16 Tracked Paragraph Property Revision ISO-8601 date
    #[serde(default)]
    pub ppr_change_date: String,
    /// Word 16 Collapsible Heading Collapsed-By-Default (`<w:pPr><w15:collapsed/></w:pPr>`)
    #[serde(default)]
    pub collapsed: bool,
    /// Word 16 Repeating Section Content Control item title (`<w15:repeatingSection><w15:sectionTitle w:val="..."/>`)
    #[serde(default)]
    pub sdt_repeating_section_title: String,
    /// Word 16 Repeating Section disallow insert/delete (`<w15:doNotAllowInsertDeleteSection w:val="1"/>`)
    #[serde(default)]
    pub sdt_repeating_disallow_insert_delete: bool,
    /// Word 16 Repeating Section item texts (`<w15:repeatingSectionItem/>` nested SDTs)
    #[serde(default)]
    pub sdt_repeating_items: Vec<String>,
    /// Word 16 Tracked List Numbering Revision author (`<w:numPr><w:numberingChange w:author="..." w:date="..." w:original="..."/></w:numPr>`)
    #[serde(default)]
    pub numbering_change_author: String,
    /// Word 16 Tracked List Numbering Revision ISO-8601 date
    #[serde(default)]
    pub numbering_change_date: String,
    /// Word 16 Tracked List Numbering Revision original numbering string (e.g. "%1:1:0:.")
    #[serde(default)]
    pub numbering_change_original: String,
    #[serde(default)]
    pub runs: Vec<WordRun>,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct WordTableCell {
    /// Cell text. Each line is a paragraph.
    #[serde(default)]
    pub text: String,
    #[serde(default)]
    pub bold: bool,
    #[serde(default)]
    pub italic: bool,
    #[serde(default)]
    pub font_family: String,
    #[serde(default)]
    pub font_size_pt: f64,
    #[serde(default)]
    pub color: String,
    #[serde(default)]
    pub shading: String,
    /// Cell horizontal text alignment: "", "left", "center", "right" (<w:jc w:val="..."/>)
    #[serde(default)]
    pub align: String,
    /// Horizontal cell span (>= 2 emits <w:gridSpan w:val="N"/>)
    #[serde(default)]
    pub col_span: u32,
    /// Cell vertical alignment: "", "top", "center", "bottom" (<w:vAlign w:val="..."/>)
    #[serde(default)]
    pub v_align: String,
    /// Vertical cell merge state: "", "restart" (<w:vMerge w:val="restart"/>), or "continue" (<w:vMerge/>)
    #[serde(default)]
    pub v_merge: String,
    /// Word 16 Table Cell Text Direction: "", "tbRl" (top-to-bottom), or "btLr" (bottom-to-top upward)
    #[serde(default)]
    pub text_direction: String,
    /// Word 16 Table Cell Diagonal Border: "", "tl2br" (top-left to bottom-right), or "tr2bl"
    #[serde(default)]
    pub diagonal_border: String,
    /// Word 16 Disable wrapping text inside table cell (`<w:noWrap/>`)
    #[serde(default)]
    pub no_wrap: bool,
    /// Word 16 Fit text to table cell width (`<w:tcFitText/>`)
    #[serde(default)]
    pub fit_text: bool,
    /// Word 16 Per-Cell Top Margin in twips (`<w:tcMar><w:top w:w="..." w:type="dxa"/></w:tcMar>`)
    #[serde(default)]
    pub margin_top_twips: u32,
    /// Word 16 Per-Cell Bottom Margin in twips
    #[serde(default)]
    pub margin_bottom_twips: u32,
    /// Word 16 Per-Cell Left Margin in twips
    #[serde(default)]
    pub margin_left_twips: u32,
    /// Word 16 Per-Cell Right Margin in twips
    #[serde(default)]
    pub margin_right_twips: u32,
    /// Word 16 Ignore End-of-Cell Glyph Marker for Row Height (`<w:hideMark/>`)
    #[serde(default)]
    pub hide_mark: bool,
    /// Word 16 Conditional Table Formatting bitmask (`<w:cnfStyle w:val="..."/>`, 12-bit string)
    #[serde(default)]
    pub cnf_style: String,
    /// Word 16 Tracked Table Cell Property Revision author (`<w:tcPrChange w:author="..." w:date="..."><w:tcPr>...</w:tcPr></w:tcPrChange>`)
    #[serde(default)]
    pub tc_pr_change_author: String,
    /// Word 16 Tracked Table Cell Property Revision ISO-8601 date
    #[serde(default)]
    pub tc_pr_change_date: String,
}

/// Word 16 Tracked Table Row Revision (`<w:trPr><w:ins .../>|<w:del .../>|<w:trPrChange .../></w:trPr>`)
#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct WordTableRowRevision {
    #[serde(default)]
    pub row_index: usize,
    /// "ins", "del", or "trPrChange"
    #[serde(default)]
    pub kind: String,
    #[serde(default)]
    pub author: String,
    #[serde(default)]
    pub date: String,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct WordTable {
    #[serde(default)]
    pub rows: Vec<Vec<WordTableCell>>,
    /// Repeat first row as header row across page breaks (<w:trPr><w:tblHeader/></w:trPr>)
    #[serde(default)]
    pub header_row: bool,
    /// Table horizontal alignment: "", "left", "center", "right" (<w:tblPr><w:jc w:val="..."/></w:tblPr>)
    #[serde(default)]
    pub align: String,
    /// Optional explicit column widths in twips (<w:tblGrid><w:gridCol w:w="..."/></w:tblGrid>)
    #[serde(default)]
    pub col_widths_twips: Vec<u32>,
    /// Alternating horizontal row banding (<w:tblLook ... w:noHBand="0"/>)
    #[serde(default)]
    pub banded_rows: bool,
    /// Optional custom table border hex color (e.g. "#185ABD")
    #[serde(default)]
    pub border_color: String,
    /// Optional uniform minimum row height in twips (<w:trPr><w:trHeight w:val="..." w:hRule="atLeast"/></w:trPr>; 0 = auto)
    #[serde(default)]
    pub row_height_twips: u32,
    /// Optional uniform cell inner margin/padding in twips (<w:tblCellMar>; 0 = Word 16 default 80/108)
    #[serde(default)]
    pub cell_margin_twips: u32,
    /// Prevent rows from splitting across page boundaries (<w:trPr><w:cantSplit/></w:trPr>)
    #[serde(default)]
    pub cant_split_rows: bool,
    /// Accessibility table caption (<w:tblPr><w:tblCaption w:val="..."/></w:tblPr>)
    #[serde(default)]
    pub caption: String,
    /// Accessibility table description (<w:tblPr><w:tblDescription w:val="..."/></w:tblPr>)
    #[serde(default)]
    pub description: String,
    /// Word 16 Table Cell Spacing half-gap in twips (<w:tblCellSpacing w:w="..." w:type="dxa"/>; 30 dxa = 3.0pt spacing)
    #[serde(default)]
    pub cell_spacing_twips: u32,
    /// Word 16 Table Conditional Formatting look flags (<w:tblLook>)
    #[serde(default)]
    pub last_row: bool,
    #[serde(default)]
    pub first_column: bool,
    #[serde(default)]
    pub last_column: bool,
    #[serde(default)]
    pub banded_columns: bool,
    /// Word 16 Fixed table layout (<w:tblLayout w:type="fixed"/>; false = AutoFit)
    #[serde(default)]
    pub layout_fixed: bool,
    /// Word 16 Floating / Around-Text wrapped table (<w:tblpPr .../><w:tblOverlap w:val="never"/>)
    #[serde(default)]
    pub wrap_around_text: bool,
    /// Word 16 Floating table horizontal alignment spec: "", "left", "center", "right" (`w:tblpXSpec`)
    #[serde(default)]
    pub float_h_align: String,
    /// Word 16 Floating table vertical offset from anchor in twips (`w:tblpY`; default 1)
    #[serde(default)]
    pub float_v_offset_twips: i32,
    /// Word 16 Table Left Indentation from margin in twips (`<w:tblInd w:w="..." w:type="dxa"/>`; 0 = default)
    #[serde(default)]
    pub indent_twips: i32,
    /// Word 16 Visually Right-to-Left table column order (`<w:bidiVisual/>` inside `<w:tblPr>`)
    #[serde(default)]
    pub bidi_visual: bool,
    /// Word 16 Table Style Row Band Size (`<w:tblStyleRowBandSize w:val="N"/>`; 0 = omit)
    #[serde(default)]
    pub style_row_band_size: u32,
    /// Word 16 Table Style Column Band Size (`<w:tblStyleColBandSize w:val="N"/>`; 0 = omit)
    #[serde(default)]
    pub style_col_band_size: u32,
    /// Word 16 Hidden table row indices (`<w:trPr><w:hidden/></w:trPr>`)
    #[serde(default)]
    pub hidden_rows: Vec<usize>,
    /// Word 16 Per-row conditional formatting bitmasks (`<w:trPr><w:cnfStyle w:val="..."/></w:trPr>`)
    #[serde(default)]
    pub row_cnf_styles: Vec<String>,
    /// Word 16 Conditional Table Style `<w:tblStylePr w:type="firstRow">` fill hex (e.g. "#185ABD")
    #[serde(default)]
    pub style_header_fill_hex: String,
    /// Word 16 Conditional Table Style `<w:tblStylePr w:type="band1Horz">` fill hex (e.g. "#E8F1FA")
    #[serde(default)]
    pub style_band_fill_hex: String,
    /// Word 16 Conditional Table Style `<w:tblStylePr w:type="lastRow">` fill hex (e.g. "#F1F5F9")
    #[serde(default)]
    pub style_last_row_fill_hex: String,
    /// Word 16 Conditional Table Style `<w:tblStylePr w:type="firstCol">` bold flag
    #[serde(default)]
    pub style_first_col_bold: bool,
    /// Word 16 Tracked Table Property Revision author (`<w:tblPrChange w:author="..." w:date="..."><w:tblPr>...</w:tblPr></w:tblPrChange>`)
    #[serde(default)]
    pub tbl_pr_change_author: String,
    /// Word 16 Tracked Table Property Revision ISO-8601 date
    #[serde(default)]
    pub tbl_pr_change_date: String,
    /// Word 16 Tracked Table Row Revisions (`<w:trPr><w:ins/>|<w:del/>|<w:trPrChange/></w:trPr>`)
    #[serde(default)]
    pub row_revisions: Vec<WordTableRowRevision>,
    /// Word 16 Tracked Table Grid Revision previous column widths in twips (`<w:tblGridChange><w:tblGrid><w:gridCol w:w="..."/></w:tblGrid></w:tblGridChange>`)
    #[serde(default)]
    pub tbl_grid_change_widths_twips: Vec<u32>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(tag = "kind")]
#[allow(clippy::large_enum_variant)]
pub enum WordBlock {
    #[serde(rename = "paragraph")]
    Paragraph(WordParagraph),
    #[serde(rename = "table")]
    Table(WordTable),
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct WordComment {
    pub id: u32,
    pub author: String,
    pub date: String,
    pub text: String,
    pub block_index: usize,
    /// Word 16 Comment Paragraph ID (`w14:paraId`, linked with `word/commentsExtended.xml`)
    #[serde(default)]
    pub para_id: String,
    /// Optional Parent Comment Paragraph ID (`w15:paraIdParent` for threaded comment replies)
    #[serde(default)]
    pub parent_para_id: String,
    /// Word 16 Resolved comment thread flag (`w15:done="1"` in `word/commentsExtended.xml`)
    #[serde(default)]
    pub done: bool,
    /// Word 16 Durable comment ID (`w16cid:durableId` in `word/commentsIds.xml` & `word/commentsExtensible.xml`)
    #[serde(default)]
    pub durable_id: String,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct WordTextBox {
    #[serde(default)]
    pub id: u32,
    #[serde(default)]
    pub name: String,
    #[serde(default)]
    pub text: String,
    #[serde(default)]
    pub x_pt: f64,
    #[serde(default)]
    pub y_pt: f64,
    #[serde(default)]
    pub w_pt: f64,
    #[serde(default)]
    pub h_pt: f64,
    #[serde(default)]
    pub fill_color: String,
    #[serde(default)]
    pub border_color: String,
    #[serde(default)]
    pub block_index: usize,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct WordFootnote {
    pub id: u32,
    pub text: String,
    #[serde(default)]
    pub block_index: usize,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct WordEndnote {
    pub id: u32,
    pub text: String,
    #[serde(default)]
    pub block_index: usize,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct WordPageSetup {
    pub width_twips: u32,
    pub height_twips: u32,
    pub margin_top_twips: u32,
    pub margin_bottom_twips: u32,
    pub margin_left_twips: u32,
    pub margin_right_twips: u32,
    pub landscape: bool,
    pub columns: u32,
    /// Draw vertical separator line between multi-column text (<w:cols ... w:sep="1"/>)
    #[serde(default)]
    pub column_line_between: bool,
    /// Multi-column spacing in twips (<w:cols ... w:space="..."/>; 0 = Word default 720)
    #[serde(default)]
    pub column_space_twips: u32,
    /// Optional explicit unequal column widths in twips (<w:cols w:equalWidth="0"><w:col w:w="..."/></w:cols>)
    #[serde(default)]
    pub column_widths_twips: Vec<u32>,
    /// Optional page border hex color (e.g. "#185ABD"); empty means no page border
    #[serde(default)]
    pub page_border_color: String,
    /// Page border width in eighths of a point (Word 16 standard: 12 = 1.5 pt)
    #[serde(default = "default_border_sz")]
    pub page_border_sz: u32,
    /// Optional starting page number (>= 1 emits <w:pgNumType w:start="N"/>; 0 = default auto)
    #[serde(default)]
    pub page_number_start: u32,
    /// Optional Word 16 page number format: "", "decimal", "lowerRoman", "upperRoman", "lowerLetter", "upperLetter"
    #[serde(default)]
    pub page_number_fmt: String,
    /// Word 16 Section Vertical Alignment: "", "top", "center", "both", "bottom" (<w:vAlign w:val="..."/>)
    #[serde(default)]
    pub vertical_align: String,
    /// Binding gutter margin in twips (<w:pgMar ... w:gutter="..."/>; 0 = none)
    #[serde(default)]
    pub gutter_twips: u32,
    /// Distance from top edge of page to header in twips (<w:pgMar w:header="..."/>; 0 = Word 16 default 720)
    #[serde(default)]
    pub header_dist_twips: u32,
    /// Distance from bottom edge of page to footer in twips (<w:pgMar w:footer="..."/>; 0 = Word 16 default 720)
    #[serde(default)]
    pub footer_dist_twips: u32,
    /// Enable Word 16 margin line numbering (<w:lnNumType .../>)
    #[serde(default)]
    pub line_numbering: bool,
    /// Line numbering interval (<w:lnNumType w:countBy="1"/>)
    #[serde(default = "default_ln_count_by")]
    pub line_num_count_by: u32,
    /// Line numbering restart mode: "", "newPage", "newSection", "continuous"
    #[serde(default)]
    pub line_num_restart: String,
    /// Word 16 Line numbering starting number (1-based user/COM value; OOXML w:start is 0-based; 0 = default 1)
    #[serde(default)]
    pub line_num_start: u32,
    /// Word 16 Line numbering distance from text in twips (`<w:lnNumType w:distance="360"/>`; 0 = auto)
    #[serde(default)]
    pub line_num_distance_twips: u32,
    /// Word 16 Page border offset reference: "" / "page" or "text" (`<w:pgBorders w:offsetFrom="..."/>`)
    #[serde(default)]
    pub page_border_offset_from: String,
    /// Word 16 Page border z-order: "" / "front" / "back" (`<w:pgBorders w:zOrder="..."/>`)
    #[serde(default)]
    pub page_border_z_order: String,
    /// Word 16 Page border display scope: "" / "allPages" / "firstPage" / "notFirstPage" (`<w:pgBorders w:display="..."/>`)
    #[serde(default)]
    pub page_border_display: String,
    /// Word 16 Page border line style: "" / "single" / "double" / "triple" / "dashed" / "dotted" / "dotDash" / "wave" / "threeDEmboss" / "threeDEngrave"
    #[serde(default)]
    pub page_border_style: String,
    /// Word 16 Page border per-side spacing in points (0 = Word default 24 pt)
    #[serde(default)]
    pub page_border_space_top: u32,
    #[serde(default)]
    pub page_border_space_bottom: u32,
    #[serde(default)]
    pub page_border_space_left: u32,
    #[serde(default)]
    pub page_border_space_right: u32,
    /// Word 16 Page border drop shadow (`w:shadow="1"` on `<w:pgBorders>` edges)
    #[serde(default)]
    pub page_border_shadow: bool,
    /// Word 16 Page border 3D frame effect (`w:frame="1"` on `<w:pgBorders>` edges)
    #[serde(default)]
    pub page_border_frame: bool,
    /// Word 16 Page number chapter heading level 1..=9 (`<w:pgNumType w:chapStyle="N"/>`; 0 = off)
    #[serde(default)]
    pub page_number_chap_style: u8,
    /// Word 16 Page number chapter separator: "", "hyphen", "period", "colon", "emDash", "enDash" (`<w:pgNumType w:chapSep="..."/>`)
    #[serde(default)]
    pub page_number_chap_sep: String,
    /// Word 16 Section Start break type: "", "nextPage", "continuous", "evenPage", "oddPage" (`<w:sectPr><w:type w:val="..."/>`)
    #[serde(default)]
    pub section_start_type: String,
    /// Word 16 Protect section for forms (`<w:sectPr><w:formProt/>`)
    #[serde(default)]
    pub section_form_prot: bool,
    /// Word 16 Suppress endnotes in this section (`<w:sectPr><w:noEndnote/>`)
    #[serde(default)]
    pub suppress_endnotes: bool,
    /// Word 16 Right-to-Left section direction (`<w:sectPr><w:bidi/>`)
    #[serde(default)]
    pub section_bidi: bool,
    /// Word 16 Place binding gutter on right margin for RTL documents (`<w:sectPr><w:rtlGutter/>`)
    #[serde(default)]
    pub rtl_gutter: bool,
    /// Word 16 Section Document Grid type: "", "default", "lines", "linesAndChars", "snapToChars" (`<w:docGrid w:type="..."/>`)
    #[serde(default)]
    pub doc_grid_type: String,
    /// Word 16 Section Document Grid line pitch in twips (`<w:docGrid w:linePitch="360"/>`; 0 = omit)
    #[serde(default)]
    pub doc_grid_line_pitch: u32,
    /// Word 16 Section Document Grid character space (`<w:docGrid w:charSpace="..."/>`; 0 = default)
    #[serde(default)]
    pub doc_grid_char_space: i32,
    /// Word 16 Section First Page Printer Paper Tray (`<w:paperSrc w:first="..."/>`; 0 = default)
    #[serde(default)]
    pub paper_src_first_tray: u32,
    /// Word 16 Section Other Pages Printer Paper Tray (`<w:paperSrc w:other="..."/>`; 0 = default)
    #[serde(default)]
    pub paper_src_other_tray: u32,
    /// Word 16 Tracked Section Property Revision author (`<w:sectPrChange w:author="..." w:date="..."><w:sectPr>...</w:sectPr></w:sectPrChange>`)
    #[serde(default)]
    pub sect_pr_change_author: String,
    /// Word 16 Tracked Section Property Revision ISO-8601 date
    #[serde(default)]
    pub sect_pr_change_date: String,
}

fn default_border_sz() -> u32 {
    12
}

fn default_ln_count_by() -> u32 {
    1
}

impl Default for WordPageSetup {
    fn default() -> Self {
        Self {
            width_twips: 11906,  // A4 width
            height_twips: 16838, // A4 height
            margin_top_twips: 1440,
            margin_bottom_twips: 1440,
            margin_left_twips: 1440,
            margin_right_twips: 1440,
            landscape: false,
            columns: 1,
            column_line_between: false,
            column_space_twips: 0,
            column_widths_twips: Vec::new(),
            page_border_color: String::new(),
            page_border_sz: default_border_sz(),
            page_number_start: 0,
            page_number_fmt: String::new(),
            vertical_align: String::new(),
            gutter_twips: 0,
            header_dist_twips: 0,
            footer_dist_twips: 0,
            line_numbering: false,
            line_num_count_by: default_ln_count_by(),
            line_num_restart: String::new(),
            line_num_start: 0,
            line_num_distance_twips: 0,
            page_border_offset_from: String::new(),
            page_border_z_order: String::new(),
            page_border_display: String::new(),
            page_border_style: String::new(),
            page_border_space_top: 0,
            page_border_space_bottom: 0,
            page_border_space_left: 0,
            page_border_space_right: 0,
            page_border_shadow: false,
            page_border_frame: false,
            page_number_chap_style: 0,
            page_number_chap_sep: String::new(),
            section_start_type: String::new(),
            section_form_prot: false,
            suppress_endnotes: false,
            section_bidi: false,
            rtl_gutter: false,
            doc_grid_type: String::new(),
            doc_grid_line_pitch: 0,
            doc_grid_char_space: 0,
            paper_src_first_tray: 0,
            paper_src_other_tray: 0,
            sect_pr_change_author: String::new(),
            sect_pr_change_date: String::new(),
        }
    }
}

/// Word 16 Custom XML Data Store part (`customXml/item{N}.xml` + `itemProps{N}.xml`)
#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct WordCustomXmlPart {
    #[serde(default)]
    pub item_id: String,
    #[serde(default)]
    pub schema_uri: String,
    #[serde(default)]
    pub xml: String,
}

/// Word 16 Glossary Document Building Block entry (`word/glossary/document.xml` `<w:docPart>`)
#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct WordGlossaryEntry {
    #[serde(default)]
    pub name: String,
    #[serde(default)]
    pub category: String,
    #[serde(default)]
    pub gallery: String,
    #[serde(default)]
    pub text: String,
    #[serde(default)]
    pub guid: String,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct WordDocumentModel {
    #[serde(default)]
    pub blocks: Vec<WordBlock>,
    #[serde(default)]
    pub header_text: String,
    #[serde(default)]
    pub footer_text: String,
    /// Separate first-page header/footer (<w:titlePg/> + header2.xml/footer2.xml with w:type="first")
    #[serde(default)]
    pub different_first_page: bool,
    #[serde(default)]
    pub first_header_text: String,
    #[serde(default)]
    pub first_footer_text: String,
    /// Separate even-page header/footer (<w:evenAndOddHeaders/> + header3.xml/footer3.xml with w:type="even")
    #[serde(default)]
    pub different_odd_even: bool,
    #[serde(default)]
    pub even_header_text: String,
    #[serde(default)]
    pub even_footer_text: String,
    #[serde(default)]
    pub comments: Vec<WordComment>,
    #[serde(default)]
    pub footnotes: Vec<WordFootnote>,
    #[serde(default)]
    pub endnotes: Vec<WordEndnote>,
    /// Optional Word 16 footnote numbering format: "", "decimal", "lowerRoman", "upperRoman", "lowerLetter", "upperLetter"
    #[serde(default)]
    pub footnote_num_fmt: String,
    #[serde(default)]
    pub page_setup: WordPageSetup,
    #[serde(default)]
    pub track_changes: bool,
    /// Word 16 Restrict Editing read-only lock (<w:documentProtection w:edit="readOnly" w:enforcement="1"/>)
    #[serde(default)]
    pub read_only_protection: bool,
    /// Word 16 Restrict Editing mode (`"", "readOnly", "comments", "trackedChanges", "forms"`)
    #[serde(default)]
    pub document_protection_edit: String,
    /// Word 16 Always Open Read-Only / Read-Only Recommended (<w:writeProtection w:recommended="1"/>)
    #[serde(default)]
    pub read_only_recommended: bool,
    /// Word 16 Book Fold Printing (<w:bookFoldPrinting/>)
    #[serde(default)]
    pub book_fold_printing: bool,
    /// Word 16 Book Fold Sheets per Booklet (<w:bookFoldPrintingSheets w:val="..."/>)
    #[serde(default)]
    pub book_fold_sheets: u32,
    /// Word 16 Gutter at Top (<w:gutterAtTop/>)
    #[serde(default)]
    pub gutter_at_top: bool,
    /// Word 16 Mirror Margins for duplex/book binding (<w:mirrorMargins/> in word/settings.xml)
    #[serde(default)]
    pub mirror_margins: bool,
    /// Word 16 Automatic Hyphenation (<w:autoHyphenation/> in word/settings.xml)
    #[serde(default)]
    pub auto_hyphenation: bool,
    /// Word 16 Hyphenation Zone in twips (<w:hyphenationZone w:val="..."/>; 0 = Word default 360)
    #[serde(default)]
    pub hyphenation_zone_twips: u32,
    /// Word 16 Limit consecutive hyphens (<w:consecutiveHyphenLimit w:val="..."/>)
    #[serde(default)]
    pub consecutive_hyphen_limit: u32,
    /// Word 16 Do not hyphenate words in ALL CAPS (<w:doNotHyphenateCaps/>)
    #[serde(default)]
    pub do_not_hyphenate_caps: bool,
    /// Word 16 Update fields automatically on open (<w:updateFields w:val="true"/>)
    #[serde(default)]
    pub update_fields_on_open: bool,
    /// Word 16 Hide spelling errors (<w:hideSpellingErrors/>)
    #[serde(default)]
    pub hide_spelling_errors: bool,
    /// Word 16 Hide grammatical errors (<w:hideGrammaticalErrors/>)
    #[serde(default)]
    pub hide_grammar_errors: bool,
    /// Word 16 Default Tab Stop interval in twips (<w:defaultTabStop w:val="..."/>; 0 = Word default 720)
    #[serde(default)]
    pub default_tab_stop_twips: u32,
    /// Word 16 Document View Mode in word/settings.xml: "", "print", "web", "outline", "normal" (draft), "masterPages" (`<w:view w:val="..."/>`)
    #[serde(default)]
    pub view_mode: String,
    /// Word 16 Saved Zoom percentage 10..=500 in word/settings.xml (`<w:zoom w:percent="..."/>`; 0 = default 100)
    #[serde(default)]
    pub zoom_percent: u32,
    /// Word 16 Saved Zoom Fit mode in word/settings.xml: "", "bestFit", "fullPage", "textFit" (`<w:zoom w:val="..."/>`)
    #[serde(default)]
    pub zoom_fit: String,
    /// Word 16 Disable Move Tracking while Track Changes is active (`<w:doNotTrackMoves/>`)
    #[serde(default)]
    pub do_not_track_moves: bool,
    /// Word 16 Disable Formatting Change Tracking (`<w:doNotTrackFormatting/>`)
    #[serde(default)]
    pub do_not_track_formatting: bool,
    /// Word 16 Disable Punctuation Kerning (`<w:noPunctuationKerning/>`)
    #[serde(default)]
    pub no_punctuation_kerning: bool,
    /// Word 16 Character Spacing Control (`<w:characterSpacingControl w:val="doNotCompress|compressPunctuation|compressPunctuationAndJapaneseKana"/>`)
    #[serde(default)]
    pub char_spacing_control: String,
    /// Word 16 Hide white space / page boundaries between pages in Print Layout (`<w:doNotDisplayPageBoundaries/>`)
    #[serde(default)]
    pub do_not_display_page_boundaries: bool,
    /// Word 16 Embed TrueType fonts in file (`<w:embedTrueTypeFonts/>` in word/settings.xml)
    #[serde(default)]
    pub embed_truetype_fonts: bool,
    /// Word 16 Embed only characters used in the document (`<w:saveSubsetFonts/>` in word/settings.xml)
    #[serde(default)]
    pub save_subset_fonts: bool,
    /// Word 16 Page border excludes header (`<w:bordersDoNotSurroundHeader/>` in word/settings.xml)
    #[serde(default)]
    pub borders_do_not_surround_header: bool,
    /// Word 16 Page border excludes footer (`<w:bordersDoNotSurroundFooter/>` in word/settings.xml)
    #[serde(default)]
    pub borders_do_not_surround_footer: bool,
    /// Word 16 Revision View filter: hide insertions/deletions (`<w:revisionView w:insDel="0"/>`)
    #[serde(default)]
    pub rev_view_hide_ins_del: bool,
    /// Word 16 Revision View filter: hide formatting markup (`<w:revisionView w:formatting="0"/>`)
    #[serde(default)]
    pub rev_view_hide_formatting: bool,
    /// Word 16 Revision View filter: hide comments markup (`<w:revisionView w:comments="0"/>`)
    #[serde(default)]
    pub rev_view_hide_comments: bool,
    /// Word 16 Locale Decimal Symbol (`<w:decimalSymbol w:val="..."/>`, e.g. "," or ".")
    #[serde(default)]
    pub decimal_symbol: String,
    /// Word 16 Locale List Separator (`<w:listSeparator w:val="..."/>`, e.g. ";" or ",")
    #[serde(default)]
    pub list_separator: String,
    /// Word 16 Remove personal information from file properties on save (`<w:removePersonalInformation/>`)
    #[serde(default)]
    pub remove_personal_information: bool,
    /// Word 16 Remove date/time from annotations (`<w:removeDateAndTime/>`)
    #[serde(default)]
    pub remove_date_and_time: bool,
    /// Word 16 Print PostScript over text (`<w:printPostScriptOverText/>`)
    #[serde(default)]
    pub print_postscript_over_text: bool,
    /// Word 16 Print only data from a form (`<w:printFormsData/>`)
    #[serde(default)]
    pub print_forms_data: bool,
    /// Word 16 Do not automatically compress pictures on save (`<w:doNotAutoCompressPictures/>`)
    #[serde(default)]
    pub do_not_auto_compress_pictures: bool,
    /// Word 16 Automatically update document styles from attached template on open (`<w:linkStyles/>`)
    #[serde(default)]
    pub link_styles: bool,
    /// Word 16 Print two pages per sheet (`<w:printTwoOnOne/>`)
    #[serde(default)]
    pub print_two_on_one: bool,
    /// Word 16 Mark spelling proofing state as clean (`<w:proofState w:spelling="clean"/>`)
    #[serde(default)]
    pub proof_spelling_clean: bool,
    /// Word 16 Mark grammar proofing state as clean (`<w:proofState w:grammar="clean"/>`)
    #[serde(default)]
    pub proof_grammar_clean: bool,
    /// Word 16 Drawing grid horizontal spacing in twips (`<w:drawingGridHorizontalSpacing w:val="..."/>`; 0 = default)
    #[serde(default)]
    pub drawing_grid_h_twips: u32,
    /// Word 16 Drawing grid vertical spacing in twips (`<w:drawingGridVerticalSpacing w:val="..."/>`; 0 = default)
    #[serde(default)]
    pub drawing_grid_v_twips: u32,
    /// Word 16 Display horizontal drawing grid every N lines (`<w:displayHorizontalDrawingGridEvery w:val="..."/>`; 0 = default)
    #[serde(default)]
    pub display_grid_h_every: u32,
    /// Word 16 Display vertical drawing grid every N lines (`<w:displayVerticalDrawingGridEvery w:val="..."/>`; 0 = default)
    #[serde(default)]
    pub display_grid_v_every: u32,
    /// Word 16 Do not use page margins for drawing grid origin (`<w:doNotUseMarginsForDrawingGridOrigin/>`)
    #[serde(default)]
    pub grid_origin_not_margin: bool,
    /// Word 16 Embed Common System Fonts (`<w:embedSystemFonts/>` in word/settings.xml)
    #[serde(default)]
    pub embed_system_fonts: bool,
    /// Word 16 Reverse Book Fold Printing (`<w:bookFoldRevPrinting/>` in word/settings.xml)
    #[serde(default)]
    pub book_fold_rev_printing: bool,
    /// Word 16 Drawing Grid Horizontal Origin in twips (`<w:drawingGridHorizontalOrigin w:val="..."/>`; 0 = default)
    #[serde(default)]
    pub drawing_grid_h_origin_twips: u32,
    /// Word 16 Drawing Grid Vertical Origin in twips (`<w:drawingGridVerticalOrigin w:val="..."/>`; 0 = default)
    #[serde(default)]
    pub drawing_grid_v_origin_twips: u32,
    /// Word 16 Kinsoku characters forbidden at end of line (`<w:noLineBreaksBefore w:val="..."/>`)
    #[serde(default)]
    pub no_line_breaks_before: String,
    /// Word 16 Kinsoku characters forbidden at start of line (`<w:noLineBreaksAfter w:val="..."/>`)
    #[serde(default)]
    pub no_line_breaks_after: String,
    /// Word 16 Strict First and Last Characters line-breaking (`<w:strictFirstAndLastChars/>`)
    #[serde(default)]
    pub strict_first_and_last_chars: bool,
    /// Word 16 Do Not Shade Form Fields (`<w:doNotShadeFormData/>`)
    #[serde(default)]
    pub do_not_shade_form_data: bool,
    /// Word 16 Save data only for forms (`<w:saveFormsData/>`)
    #[serde(default)]
    pub save_forms_data: bool,
    /// Word 16 Footnote position: "", "pageBottom", "beneathText", "sectEnd", "docEnd" (`<w:footnotePr><w:pos w:val="..."/>`)
    #[serde(default)]
    pub footnote_pos: String,
    /// Word 16 Footnote starting number (`<w:footnotePr><w:numStart w:val="N"/>`; 0/1 = default 1)
    #[serde(default)]
    pub footnote_num_start: u32,
    /// Word 16 Footnote numbering restart rule: "", "continuous", "eachSect", "eachPage" (`<w:footnotePr><w:numRestart w:val="..."/>`)
    #[serde(default)]
    pub footnote_num_restart: String,
    /// Word 16 Endnote position: "", "sectEnd", "docEnd" (`<w:endnotePr><w:pos w:val="..."/>`)
    #[serde(default)]
    pub endnote_pos: String,
    /// Word 16 Endnote number format: "", "decimal", "lowerRoman", "upperRoman", "lowerLetter", "upperLetter" (`<w:endnotePr><w:numFmt w:val="..."/>`)
    #[serde(default)]
    pub endnote_num_fmt: String,
    /// Word 16 Endnote starting number (`<w:endnotePr><w:numStart w:val="N"/>`; 0/1 = default 1)
    #[serde(default)]
    pub endnote_num_start: u32,
    /// Word 16 Endnote numbering restart rule: "", "continuous", "eachSect" (`<w:endnotePr><w:numRestart w:val="..."/>`)
    #[serde(default)]
    pub endnote_num_restart: String,
    /// Word 16 Theme Font Languages (`<w:themeFontLang w:val="..." w:eastAsia="..." w:bidi="..."/>`)
    #[serde(default)]
    pub theme_font_lang_latin: String,
    #[serde(default)]
    pub theme_font_lang_ea: String,
    #[serde(default)]
    pub theme_font_lang_bidi: String,
    /// Word 16 Lock theme (`<w:styleLockTheme/>`)
    #[serde(default)]
    pub style_lock_theme: bool,
    /// Word 16 Lock Quick Style set (`<w:styleLockQFSet/>`)
    #[serde(default)]
    pub style_lock_qf_set: bool,
    /// Word 16 Exclude subdocuments from word count statistics (`<w:doNotIncludeSubdocsInStats/>`)
    #[serde(default)]
    pub do_not_include_subdocs_in_stats: bool,
    /// Word 16 Compatibility mode level (11, 12, 14, 15 -> `<w:compat><w:compatSetting w:name="compatibilityMode" .../></w:compat>`; 0 = omit)
    #[serde(default)]
    pub compat_mode: u32,
    /// Word 16 Forms design mode (`<w:formsDesign/>`)
    #[serde(default)]
    pub forms_design: bool,
    /// Word 16 Align paragraph and table borders with page border (`<w:alignBordersAndEdges/>`)
    #[serde(default)]
    pub align_borders_and_edges: bool,
    /// Word 16 Always show placeholder text for empty structured document tags (`<w:alwaysShowPlaceholderText/>`)
    #[serde(default)]
    pub always_show_placeholder_text: bool,
    /// Word 16 Style applied on Click and Type (`<w:clickAndTypeStyle w:val="..."/>`)
    #[serde(default)]
    pub click_and_type_style: String,
    /// Word 16 Default table style name (`<w:defaultTableStyle w:val="..."/>`)
    #[serde(default)]
    pub default_table_style: String,
    /// Word 16 Document Variables (`word/settings.xml`: `<w:docVars><w:docVar w:name="..." w:val="..."/></w:docVars>`)
    #[serde(default)]
    pub doc_vars: Vec<(String, String)>,
    /// Word 16 Document Classification Type (`<w:documentType w:val="letter|eMail|notSpecified"/>`)
    #[serde(default)]
    pub document_type: String,
    /// Word 16 Save Preview Picture (`<w:savePreviewPicture/>`)
    #[serde(default)]
    pub save_preview_picture: bool,
    /// Word 16 AutoFormat Override (`<w:autoFormatOverride/>`)
    #[serde(default)]
    pub auto_format_override: bool,
    /// Word 16 AutoSummarize Summary Length percentage 1..=100 (`<w:summaryLength w:val="N"/>`; 0 = omit)
    #[serde(default)]
    pub summary_length: u32,
    /// Word 16 Do Not Validate Against Custom XML Schema (`<w:doNotValidateAgainstSchema/>`)
    #[serde(default)]
    pub do_not_validate_against_schema: bool,
    /// Word 16 Save Custom XML Data Only (`<w:saveXmlDataOnly/>`)
    #[serde(default)]
    pub save_xml_data_only: bool,
    /// Word 16 Attached Document Template path/URL (`word/_rels/settings.xml.rels` + `<w:attachedTemplate r:id="rId1"/>`)
    #[serde(default)]
    pub attached_template: String,
    /// Word 16 Revision Save ID Root 8-hex string (`<w:rsids><w:rsidRoot w:val="..."/>`)
    #[serde(default)]
    pub rsid_root: String,
    /// Word 16 Revision Save ID table 8-hex strings (`<w:rsids><w:rsid w:val="..."/>...</w:rsids>`)
    #[serde(default)]
    pub rsids: Vec<String>,
    /// Word 16 Active Writing Style proofing language (`<w:activeWritingStyle w:lang="..." .../>`)
    #[serde(default)]
    pub active_writing_style_lang: String,
    /// Word 16 Mail Merge document type: "", "formLetters", "mailingLabels", "envelopes", "catalog"
    #[serde(default)]
    pub mail_merge_doc_type: String,
    /// Word 16 Mail Merge data type: "", "textFile", "spreadsheet", "database", "native"
    #[serde(default)]
    pub mail_merge_data_type: String,
    /// Word 16 Mail Merge SQL/table query (`<w:mailMerge><w:query w:val="..."/></w:mailMerge>`)
    #[serde(default)]
    pub mail_merge_query: String,
    /// Word 16 Mail Merge external data source path/URL (`word/_rels/settings.xml.rels` `mailMergeSource`)
    #[serde(default)]
    pub mail_merge_data_source: String,
    /// Extended properties (`docProps/app.xml`: `<Company>`, `<Manager>`, `<HyperlinkBase>`)
    #[serde(default)]
    pub doc_company: String,
    #[serde(default)]
    pub doc_manager: String,
    #[serde(default)]
    pub doc_hyperlink_base: String,
    /// Optional page background tint hex (e.g. "#FEFCE8")
    #[serde(default)]
    pub page_color: String,
    /// Optional page watermark text (persisted via docProps/custom.xml)
    #[serde(default)]
    pub watermark: String,
    /// Document metadata (docProps/core.xml)
    #[serde(default)]
    pub doc_title: String,
    #[serde(default)]
    pub doc_author: String,
    #[serde(default)]
    pub doc_subject: String,
    #[serde(default)]
    pub doc_keywords: String,
    /// Document category (docProps/core.xml <cp:category>)
    #[serde(default)]
    pub doc_category: String,
    /// Document description / comments (docProps/core.xml <dc:description>)
    #[serde(default)]
    pub doc_description: String,
    /// Document content status (docProps/core.xml <cp:contentStatus>, e.g. "Draft", "Final")
    #[serde(default)]
    pub doc_status: String,
    /// Core properties extended (docProps/core.xml: lastModifiedBy, revision, created, modified, language)
    #[serde(default)]
    pub doc_last_modified_by: String,
    #[serde(default)]
    pub doc_revision: String,
    #[serde(default)]
    pub doc_created_utc: String,
    #[serde(default)]
    pub doc_modified_utc: String,
    #[serde(default)]
    pub doc_language: String,
    /// Word 16 Custom Document Properties persisted in docProps/custom.xml
    #[serde(default)]
    pub custom_props: HashMap<String, String>,
    /// Word 16 Floating Anchored Text Boxes (<wps:wsp txBox="1"> / <w:txbxContent>)
    #[serde(default)]
    pub text_boxes: Vec<WordTextBox>,
    /// Word 16 Custom XML Data Store parts (customXml/item{N}.xml + itemProps{N}.xml)
    #[serde(default)]
    pub custom_xml_parts: Vec<WordCustomXmlPart>,
    /// Word 16 Glossary Document Building Block entries (`word/glossary/document.xml`)
    #[serde(default)]
    pub glossary_entries: Vec<WordGlossaryEntry>,
    /// Map image filename -> base64 PNG/JPG bytes
    #[serde(default)]
    pub media: HashMap<String, String>,
}

fn normalize_footnote_num_fmt(raw: &str) -> &'static str {
    match raw.trim() {
        "decimal" => "decimal",
        "lowerRoman" | "lower_roman" => "lowerRoman",
        "upperRoman" | "upper_roman" => "upperRoman",
        "lowerLetter" | "lower_letter" => "lowerLetter",
        "upperLetter" | "upper_letter" => "upperLetter",
        _ => "",
    }
}

fn parse_footnote_num_fmt_from_xml(xml: &str) -> String {
    let mut r = Reader::from_str(xml);
    let mut in_fn_pr = false;
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) => {
                if e.name().as_ref() == "w:footnotePr" {
                    in_fn_pr = true;
                }
            }
            Ok(Event::Empty(ref e)) => {
                if in_fn_pr && e.name().as_ref() == "w:numFmt" {
                    if let Some(v) = parse_attr(e, "val") {
                        let norm = normalize_footnote_num_fmt(&v);
                        if !norm.is_empty() {
                            return norm.to_string();
                        }
                    }
                }
            }
            Ok(Event::End(ref e)) => {
                if e.name().as_ref() == "w:footnotePr" {
                    in_fn_pr = false;
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    String::new()
}

fn xml_escape(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for ch in s.chars() {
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

fn read_zip_text(archive: &mut ZipArchive<Cursor<&[u8]>>, name: &str) -> Option<String> {
    let mut f = archive.by_name(name).ok()?;
    let mut s = String::new();
    f.read_to_string(&mut s).ok()?;
    Some(s)
}

fn parse_rels_full(xml: &str) -> (HashMap<String, String>, HashMap<String, String>) {
    let mut targets = HashMap::new();
    let mut hyperlinks = HashMap::new();
    let mut r = Reader::from_str(xml);
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                if e.name().as_ref().ends_with("Relationship") {
                    if let (Some(id), Some(target)) = (parse_attr(e, "Id"), parse_attr(e, "Target"))
                    {
                        let rtype = parse_attr(e, "Type").unwrap_or_default();
                        let tmode = parse_attr(e, "TargetMode").unwrap_or_default();
                        if tmode.eq_ignore_ascii_case("External") || rtype.ends_with("/hyperlink") {
                            hyperlinks.insert(id.clone(), target.clone());
                        }
                        targets.insert(id, target);
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    (targets, hyperlinks)
}

fn parse_custom_properties(xml: &str) -> (String, HashMap<String, String>) {
    let mut r = Reader::from_str(xml);
    let mut cur_name = String::new();
    let mut in_val = false;
    let mut cur_val = String::new();
    let mut watermark = String::new();
    let mut props: HashMap<String, String> = HashMap::new();
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag.ends_with("property") {
                    cur_name = parse_attr(e, "name").unwrap_or_default();
                    cur_val.clear();
                } else if !cur_name.is_empty()
                    && (tag.ends_with("lpwstr")
                        || tag.ends_with("i4")
                        || tag.ends_with("bool")
                        || tag.ends_with("r8"))
                {
                    in_val = true;
                }
            }
            Ok(Event::End(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag.ends_with("property") {
                    if cur_name == "HMSWatermark" {
                        watermark = cur_val.clone();
                    } else if !cur_name.is_empty() {
                        props.insert(cur_name.clone(), cur_val.clone());
                    }
                    cur_name.clear();
                    cur_val.clear();
                    in_val = false;
                } else if in_val {
                    in_val = false;
                }
            }
            Ok(Event::Text(ref t)) => {
                if !cur_name.is_empty() && in_val {
                    cur_val.push_str(t.as_ref());
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    (watermark, props)
}

fn parse_vml_watermark(xml: &str) -> String {
    let mut r = Reader::from_str(xml);
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag == "v:textpath" || tag.ends_with(":textpath") {
                    if let Some(s) = parse_attr(e, "string") {
                        let t = s.trim();
                        if !t.is_empty() {
                            return t.to_string();
                        }
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    String::new()
}

fn build_watermark_vml_xml(text: &str) -> String {
    let esc = xml_escape(text.trim());
    format!(
        r##"<w:p><w:r><w:rPr><w:noProof/></w:rPr><w:pict><v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/><v:f eqn="mid @5 @6"/><v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/><v:f eqn="mid @6 @7"/><v:f eqn="sum @6 0 @5"/></v:formulas><v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/><v:textpath on="t" fitshape="t"/><v:handles><v:h position="#0,bottomRight" xrange="6629,14971"/></v:handles><o:lock v:ext="edit" text="t" shapetype="t"/></v:shapetype><v:shape id="PowerPlusWaterMarkObject1" o:spid="_x0000_s1025" type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:468pt;height:117pt;rotation:315;z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" fillcolor="#d0d0d0" stroked="f"><v:fill opacity=".5"/><v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" trim="t" fitpath="t" string="{esc}"/></v:shape></w:pict></w:r></w:p>"##
    )
}

#[derive(Default)]
struct WordCoreProps {
    title: String,
    author: String,
    subject: String,
    keywords: String,
    category: String,
    description: String,
    status: String,
    last_modified_by: String,
    revision: String,
    created_utc: String,
    modified_utc: String,
    language: String,
}

fn parse_core_props(xml: &str) -> WordCoreProps {
    let mut r = Reader::from_str(xml);
    let mut out = WordCoreProps::default();
    let mut cur_field = "";
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                cur_field = if tag.ends_with("title") {
                    "title"
                } else if tag.ends_with("creator") {
                    "creator"
                } else if tag.ends_with("subject") {
                    "subject"
                } else if tag.ends_with("keywords") {
                    "keywords"
                } else if tag.ends_with("category") {
                    "category"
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
                } else if tag.ends_with("language") {
                    "language"
                } else {
                    ""
                };
            }
            Ok(Event::End(_)) => cur_field = "",
            Ok(Event::Text(ref t)) => match cur_field {
                "title" => out.title.push_str(t.as_ref()),
                "creator" => out.author.push_str(t.as_ref()),
                "subject" => out.subject.push_str(t.as_ref()),
                "keywords" => out.keywords.push_str(t.as_ref()),
                "category" => out.category.push_str(t.as_ref()),
                "description" => out.description.push_str(t.as_ref()),
                "contentStatus" => out.status.push_str(t.as_ref()),
                "lastModifiedBy" => out.last_modified_by.push_str(t.as_ref()),
                "revision" => out.revision.push_str(t.as_ref()),
                "created" => out.created_utc.push_str(t.as_ref()),
                "modified" => out.modified_utc.push_str(t.as_ref()),
                "language" => out.language.push_str(t.as_ref()),
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

fn omml_run_xml(text: &str) -> String {
    if text.is_empty() {
        return String::new();
    }
    format!(
        r#"<m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t xml:space="preserve">{}</m:t></m:r>"#,
        xml_escape(text)
    )
}

fn omml_read_group(chars: &[char], idx: &mut usize) -> String {
    if *idx >= chars.len() {
        return String::new();
    }
    let open = chars[*idx];
    if open == '(' || open == '{' {
        let close = if open == '(' { ')' } else { '}' };
        *idx += 1;
        let mut depth = 1usize;
        let mut buf = String::new();
        while *idx < chars.len() {
            let c = chars[*idx];
            *idx += 1;
            if c == open {
                depth += 1;
                buf.push(c);
            } else if c == close {
                depth -= 1;
                if depth == 0 {
                    break;
                }
                buf.push(c);
            } else {
                buf.push(c);
            }
        }
        buf
    } else {
        let mut buf = String::new();
        while *idx < chars.len() && (chars[*idx].is_alphanumeric() || chars[*idx] == '.') {
            buf.push(chars[*idx]);
            *idx += 1;
        }
        if buf.is_empty() && *idx < chars.len() {
            buf.push(chars[*idx]);
            *idx += 1;
        }
        buf
    }
}

fn omml_encode_expr(expr: &str) -> String {
    let trimmed = expr.trim();
    if trimmed.is_empty() {
        return String::new();
    }
    // Split top-level '+' / '-' / '=' while respecting parentheses/braces
    let chars: Vec<char> = trimmed.chars().collect();
    let mut parts: Vec<(Option<char>, String)> = Vec::new();
    let mut depth = 0i32;
    let mut start = 0usize;
    let mut pending_op: Option<char> = None;
    for (i, &c) in chars.iter().enumerate() {
        match c {
            '(' | '{' => depth += 1,
            ')' | '}' => depth = (depth - 1).max(0),
            '=' | '+' | '-' if depth == 0 && i > start => {
                let seg: String = chars[start..i].iter().collect();
                parts.push((pending_op, seg.trim().to_string()));
                pending_op = Some(c);
                start = i + 1;
            }
            _ => {}
        }
    }
    if parts.is_empty() {
        // Check for top-level fraction '/'
        let mut fdepth = 0i32;
        let mut slash_pos: Option<usize> = None;
        for (i, &c) in chars.iter().enumerate() {
            match c {
                '(' | '{' => fdepth += 1,
                ')' | '}' => fdepth = (fdepth - 1).max(0),
                '/' if fdepth == 0 => {
                    slash_pos = Some(i);
                    break;
                }
                _ => {}
            }
        }
        if let Some(sp) = slash_pos {
            let num_raw: String = chars[..sp].iter().collect();
            let den_raw: String = chars[sp + 1..].iter().collect();
            let strip_outer = |s: &str| -> String {
                let t = s.trim();
                if ((t.starts_with('(') && t.ends_with(')'))
                    || (t.starts_with('{') && t.ends_with('}')))
                    && t.len() >= 2
                {
                    let inner = &t[1..t.len() - 1];
                    let mut d = 0i32;
                    let mut ok = true;
                    for ch in inner.chars() {
                        if ch == '(' || ch == '{' {
                            d += 1;
                        } else if ch == ')' || ch == '}' {
                            d -= 1;
                            if d < 0 {
                                ok = false;
                                break;
                            }
                        }
                    }
                    if ok && d == 0 {
                        return inner.to_string();
                    }
                }
                t.to_string()
            };
            let num_xml = omml_encode_expr(&strip_outer(&num_raw));
            let den_xml = omml_encode_expr(&strip_outer(&den_raw));
            return format!("<m:f><m:num>{num_xml}</m:num><m:den>{den_xml}</m:den></m:f>");
        }
        return omml_encode_term(trimmed);
    }
    let tail: String = chars[start..].iter().collect();
    parts.push((pending_op, tail.trim().to_string()));
    let mut out = String::new();
    for (op, seg) in parts {
        if let Some(oc) = op {
            out.push_str(&omml_run_xml(&format!(" {oc} ")));
        }
        if !seg.is_empty() {
            out.push_str(&omml_encode_expr(&seg));
        }
    }
    out
}

fn omml_encode_term(term: &str) -> String {
    let chars: Vec<char> = term.chars().collect();
    let mut out = String::new();
    let mut plain = String::new();
    let mut i = 0usize;
    while i < chars.len() {
        // Recognize sqrt(...)
        if i + 5 <= chars.len()
            && chars[i] == 's'
            && chars[i + 1] == 'q'
            && chars[i + 2] == 'r'
            && chars[i + 3] == 't'
            && (chars[i + 4] == '(' || chars[i + 4] == '{')
        {
            if !plain.is_empty() {
                out.push_str(&omml_run_xml(&plain));
                plain.clear();
            }
            i += 4;
            let inner = omml_read_group(&chars, &mut i);
            let inner_xml = omml_encode_expr(&inner);
            out.push_str(&format!(
                r#"<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{inner_xml}</m:e></m:rad>"#
            ));
            continue;
        }
        // Check superscript/subscript on current token
        if (chars[i] == '^' || chars[i] == '_') && (!plain.is_empty() || !out.is_empty()) {
            let op = chars[i];
            i += 1;
            let script_raw = omml_read_group(&chars, &mut i);
            let script_xml = omml_encode_expr(&script_raw);
            let base_ch = plain.pop();
            if !plain.is_empty() {
                out.push_str(&omml_run_xml(&plain));
                plain.clear();
            }
            let base_xml = if let Some(bc) = base_ch {
                omml_run_xml(&bc.to_string())
            } else {
                omml_run_xml("x")
            };
            if op == '^' {
                out.push_str(&format!(
                    "<m:sSup><m:e>{base_xml}</m:e><m:sup>{script_xml}</m:sup></m:sSup>"
                ));
            } else {
                out.push_str(&format!(
                    "<m:sSub><m:e>{base_xml}</m:e><m:sub>{script_xml}</m:sub></m:sSub>"
                ));
            }
            continue;
        }
        plain.push(chars[i]);
        i += 1;
    }
    if !plain.is_empty() {
        out.push_str(&omml_run_xml(&plain));
    }
    out
}

fn build_omml_para_xml(expr: &str) -> String {
    let inner = omml_encode_expr(expr);
    if inner.is_empty() {
        return String::new();
    }
    format!("<m:oMathPara><m:oMath>{inner}</m:oMath></m:oMathPara>")
}

#[derive(Debug, Clone)]
enum OmFrame {
    Root(String),
    Frac { num: String, den: String, slot: u8 }, // 1=num, 2=den
    Sup { base: String, sup: String, slot: u8 }, // 1=e, 2=sup
    Sub { base: String, sub: String, slot: u8 }, // 1=e, 2=sub
    Rad { body: String, in_e: bool },
}

impl OmFrame {
    fn push_str(&mut self, s: &str) {
        match self {
            OmFrame::Root(buf) => buf.push_str(s),
            OmFrame::Frac { num, den, slot } => match *slot {
                1 => num.push_str(s),
                2 => den.push_str(s),
                _ => {}
            },
            OmFrame::Sup { base, sup, slot } => match *slot {
                1 => base.push_str(s),
                2 => sup.push_str(s),
                _ => {}
            },
            OmFrame::Sub { base, sub, slot } => match *slot {
                1 => base.push_str(s),
                2 => sub.push_str(s),
                _ => {}
            },
            OmFrame::Rad { body, in_e } => {
                if *in_e {
                    body.push_str(s);
                }
            }
        }
    }
}

fn parse_simple_hf_text(xml: &str) -> String {
    let mut r = Reader::from_str(xml);
    let mut lines = Vec::new();
    let mut cur = String::new();
    let mut in_t = false;
    let mut in_instr = false;
    let mut fld_depth = 0u32;
    let mut in_fld_result = false;
    let mut instr_buf = String::new();
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag == "w:t" {
                    in_t = true;
                } else if tag == "w:instrText" {
                    in_instr = true;
                    instr_buf.clear();
                } else if tag == "w:fldSimple" {
                    if let Some(instr) = parse_attr(e, "instr") {
                        let up = instr.to_ascii_uppercase();
                        if up.contains("NUMPAGES") {
                            cur.push_str("{NUMPAGES}");
                            fld_depth += 1;
                            in_fld_result = true;
                        } else if up.contains("PAGE") {
                            cur.push_str("{PAGE}");
                            fld_depth += 1;
                            in_fld_result = true;
                        }
                    }
                }
            }
            Ok(Event::Empty(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag == "w:fldChar" {
                    match parse_attr(e, "fldCharType").as_deref() {
                        Some("begin") => {
                            fld_depth += 1;
                            in_fld_result = false;
                            instr_buf.clear();
                        }
                        Some("separate") => {
                            let up = instr_buf.to_ascii_uppercase();
                            if up.contains("NUMPAGES") {
                                cur.push_str("{NUMPAGES}");
                                in_fld_result = true;
                            } else if up.contains("PAGE") {
                                cur.push_str("{PAGE}");
                                in_fld_result = true;
                            }
                        }
                        Some("end") => {
                            fld_depth = fld_depth.saturating_sub(1);
                            in_fld_result = false;
                            instr_buf.clear();
                        }
                        _ => {}
                    }
                }
            }
            Ok(Event::End(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag == "w:t" {
                    in_t = false;
                } else if tag == "w:instrText" {
                    in_instr = false;
                } else if tag == "w:fldSimple" {
                    fld_depth = fld_depth.saturating_sub(1);
                    in_fld_result = false;
                } else if tag == "w:p" {
                    if !cur.trim().is_empty() {
                        lines.push(cur.clone());
                    }
                    cur.clear();
                }
            }
            Ok(Event::Text(ref t)) => {
                if in_instr {
                    instr_buf.push_str(t.as_ref());
                } else if in_t && !(fld_depth > 0 && in_fld_result) {
                    cur.push_str(t.as_ref());
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    lines.join("\n")
}

fn find_next_hf_token(rest: &str) -> Option<(usize, usize, &'static str)> {
    let candidates = [
        ("{NUMPAGES}", "NUMPAGES"),
        ("{TONGTRANG}", "NUMPAGES"),
        ("{PAGE}", "PAGE"),
        ("{TRANG}", "PAGE"),
    ];
    let mut best: Option<(usize, usize, &'static str)> = None;
    for (tok, instr) in candidates {
        if let Some(pos) = rest.find(tok) {
            if best.is_none_or(|(bpos, _, _)| pos < bpos) {
                best = Some((pos, tok.len(), instr));
            }
        }
    }
    best
}

fn build_hf_runs_xml(text: &str) -> String {
    let mut out = String::new();
    let mut rest = text;
    while let Some((pos, token_len, instr)) = find_next_hf_token(rest) {
        let before = &rest[..pos];
        if !before.is_empty() {
            out.push_str(&format!(
                r#"<w:r><w:t xml:space="preserve">{}</w:t></w:r>"#,
                xml_escape(before)
            ));
        }
        out.push_str(&format!(
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> {instr} \* MERGEFORMAT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
        ));
        rest = &rest[pos + token_len..];
    }
    if !rest.is_empty() || out.is_empty() {
        out.push_str(&format!(
            r#"<w:r><w:t xml:space="preserve">{}</w:t></w:r>"#,
            xml_escape(rest)
        ));
    }
    out
}

fn parse_endnotes_xml(xml: &str) -> Vec<WordEndnote> {
    let mut out = Vec::new();
    let mut r = Reader::from_str(xml);
    let mut cur: Option<WordEndnote> = None;
    let mut in_t = false;
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag == "w:endnote" {
                    let etype = parse_attr(e, "type").unwrap_or_default();
                    let id_i = parse_attr(e, "id")
                        .and_then(|v| v.parse::<i32>().ok())
                        .unwrap_or(-1);
                    if id_i > 0 && etype.is_empty() {
                        cur = Some(WordEndnote {
                            id: id_i as u32,
                            text: String::new(),
                            block_index: 0,
                        });
                    }
                } else if tag == "w:t" && cur.is_some() {
                    in_t = true;
                }
            }
            Ok(Event::End(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag == "w:t" {
                    in_t = false;
                } else if tag == "w:endnote" {
                    if let Some(mut en) = cur.take() {
                        en.text = en.text.trim().to_string();
                        out.push(en);
                    }
                }
            }
            Ok(Event::Text(ref t)) => {
                if in_t {
                    if let Some(ref mut en) = cur {
                        en.text.push_str(t.as_ref());
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

fn parse_footnotes_xml(xml: &str) -> Vec<WordFootnote> {
    let mut out = Vec::new();
    let mut r = Reader::from_str(xml);
    let mut cur: Option<WordFootnote> = None;
    let mut in_t = false;
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag == "w:footnote" {
                    let ftype = parse_attr(e, "type").unwrap_or_default();
                    let id_i = parse_attr(e, "id")
                        .and_then(|v| v.parse::<i32>().ok())
                        .unwrap_or(-1);
                    if id_i > 0 && ftype.is_empty() {
                        cur = Some(WordFootnote {
                            id: id_i as u32,
                            text: String::new(),
                            block_index: 0,
                        });
                    }
                } else if tag == "w:t" && cur.is_some() {
                    in_t = true;
                }
            }
            Ok(Event::End(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag == "w:t" {
                    in_t = false;
                } else if tag == "w:footnote" {
                    if let Some(mut f) = cur.take() {
                        f.text = f.text.trim().to_string();
                        out.push(f);
                    }
                }
            }
            Ok(Event::Text(ref t)) => {
                if in_t {
                    if let Some(ref mut f) = cur {
                        f.text.push_str(t.as_ref());
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

fn parse_comments_xml(xml: &str) -> Vec<WordComment> {
    let mut comments = Vec::new();
    let mut r = Reader::from_str(xml);
    let mut cur: Option<WordComment> = None;
    let mut in_t = false;
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag == "w:comment" {
                    let id = parse_attr(e, "id")
                        .and_then(|v| v.parse::<u32>().ok())
                        .unwrap_or(0);
                    let author = parse_attr(e, "author").unwrap_or_else(|| "User".to_string());
                    let date = parse_attr(e, "date").unwrap_or_default();
                    cur = Some(WordComment {
                        id,
                        author,
                        date,
                        text: String::new(),
                        block_index: 0,
                        para_id: String::new(),
                        parent_para_id: String::new(),
                        done: false,
                        durable_id: String::new(),
                    });
                } else if tag == "w:p" {
                    if let Some(ref mut c) = cur {
                        if c.para_id.is_empty() {
                            if let Some(pid) = parse_attr(e, "paraId") {
                                c.para_id = pid;
                            }
                        }
                    }
                } else if tag == "w:t" {
                    in_t = true;
                }
            }
            Ok(Event::End(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag == "w:t" {
                    in_t = false;
                } else if tag == "w:comment" {
                    if let Some(c) = cur.take() {
                        comments.push(c);
                    }
                }
            }
            Ok(Event::Text(ref t)) => {
                if in_t {
                    if let Some(ref mut c) = cur {
                        c.text.push_str(t.as_ref());
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    comments
}

fn parse_comments_extended_xml(xml: &str) -> HashMap<String, (String, bool)> {
    let mut map: HashMap<String, (String, bool)> = HashMap::new();
    let mut r = Reader::from_str(xml);
    loop {
        match r.read_event() {
            Ok(Event::Empty(ref e)) | Ok(Event::Start(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag == "w15:commentEx" || tag.ends_with(":commentEx") {
                    if let Some(pid) = parse_attr(e, "paraId") {
                        let parent = parse_attr(e, "paraIdParent").unwrap_or_default();
                        let done = parse_attr(e, "done").as_deref() == Some("1");
                        map.insert(pid, (parent, done));
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    map
}

fn parse_doc_field_kind(instr: &str) -> Option<String> {
    for tok in instr.split_whitespace() {
        let up = tok.trim_matches('"').to_ascii_uppercase();
        if matches!(up.as_str(), "NUMWORDS" | "NUMCHARS" | "AUTHOR" | "TITLE") {
            return Some(up);
        }
    }
    None
}

fn parse_xe_field_entry(instr: &str) -> Option<String> {
    let trimmed = instr.trim();
    let rest = trimmed
        .strip_prefix("XE")
        .or_else(|| trimmed.strip_prefix("xe"))
        .or_else(|| trimmed.strip_prefix("Xe"))?;
    let rest = rest.trim_start();
    if let Some(after_q) = rest.strip_prefix('"') {
        let mut out = String::new();
        let mut chars = after_q.chars();
        while let Some(ch) = chars.next() {
            if ch == '\\' {
                if let Some(next_ch) = chars.next() {
                    out.push(next_ch);
                }
            } else if ch == '"' {
                break;
            } else {
                out.push(ch);
            }
        }
        let clean = out.trim().to_string();
        if !clean.is_empty() {
            return Some(clean);
        }
    } else if !rest.is_empty() {
        let token = rest.split('\\').next().unwrap_or(rest).trim();
        if !token.is_empty() {
            return Some(token.to_string());
        }
    }
    None
}

fn is_index_field_instr(instr: &str) -> bool {
    instr
        .split_whitespace()
        .next()
        .map(|tok| tok.eq_ignore_ascii_case("INDEX"))
        .unwrap_or(false)
}

#[derive(Debug, Clone, Default)]
struct ParsedTableStyleMeta {
    row_band: u32,
    col_band: u32,
    header_fill_hex: String,
    band_fill_hex: String,
    last_row_fill_hex: String,
    first_col_bold: bool,
}

fn table_style_id_for_table(tbl: &WordTable) -> Option<String> {
    let hdr = tbl
        .style_header_fill_hex
        .trim()
        .trim_start_matches('#')
        .to_ascii_uppercase();
    let bnd = tbl
        .style_band_fill_hex
        .trim()
        .trim_start_matches('#')
        .to_ascii_uppercase();
    let lst = tbl
        .style_last_row_fill_hex
        .trim()
        .trim_start_matches('#')
        .to_ascii_uppercase();
    let has_cond =
        !hdr.is_empty() || !bnd.is_empty() || !lst.is_empty() || tbl.style_first_col_bold;
    if has_cond {
        let mut sid = format!(
            "HMSTableCondR{}C{}",
            tbl.style_row_band_size, tbl.style_col_band_size
        );
        if !hdr.is_empty() {
            sid.push('H');
            sid.push_str(&hdr);
        }
        if !bnd.is_empty() {
            sid.push('B');
            sid.push_str(&bnd);
        }
        if !lst.is_empty() {
            sid.push('L');
            sid.push_str(&lst);
        }
        if tbl.style_first_col_bold {
            sid.push_str("FC1");
        }
        Some(sid)
    } else if tbl.style_row_band_size >= 1 || tbl.style_col_band_size >= 1 {
        Some(format!(
            "HMSTableBand_R{}_C{}",
            tbl.style_row_band_size, tbl.style_col_band_size
        ))
    } else {
        None
    }
}

fn parse_table_styles_from_styles_xml(xml: &str) -> HashMap<String, ParsedTableStyleMeta> {
    let mut out: HashMap<String, ParsedTableStyleMeta> = HashMap::new();
    let mut r = Reader::from_str(xml);
    let mut cur_id: Option<String> = None;
    let mut cur = ParsedTableStyleMeta::default();
    let mut cur_cond_type = String::new();
    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag == "w:style" {
                    let stype = parse_attr(e, "type").unwrap_or_default();
                    if stype == "table" {
                        cur_id = parse_attr(e, "styleId");
                        cur = ParsedTableStyleMeta::default();
                        cur_cond_type.clear();
                    } else {
                        cur_id = None;
                    }
                } else if cur_id.is_some() {
                    match tag {
                        "w:tblStyleRowBandSize" => {
                            if let Some(v) =
                                parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                            {
                                cur.row_band = v;
                            }
                        }
                        "w:tblStyleColBandSize" => {
                            if let Some(v) =
                                parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                            {
                                cur.col_band = v;
                            }
                        }
                        "w:tblStylePr" => {
                            cur_cond_type = parse_attr(e, "type").unwrap_or_default();
                        }
                        "w:shd" if !cur_cond_type.is_empty() => {
                            if let Some(f) = parse_attr(e, "fill") {
                                let clean = f.trim().trim_start_matches('#');
                                if clean.len() == 6 && clean.chars().all(|c| c.is_ascii_hexdigit())
                                {
                                    let hx = format!("#{}", clean.to_ascii_uppercase());
                                    match cur_cond_type.as_str() {
                                        "firstRow" => cur.header_fill_hex = hx,
                                        "band1Horz" => cur.band_fill_hex = hx,
                                        "lastRow" => cur.last_row_fill_hex = hx,
                                        _ => {}
                                    }
                                }
                            }
                        }
                        "w:b"
                            if cur_cond_type == "firstCol"
                                && parse_attr(e, "val").as_deref() != Some("0") =>
                        {
                            cur.first_col_bold = true;
                        }
                        _ => {}
                    }
                }
            }
            Ok(Event::Empty(ref e)) => {
                if cur_id.is_some() {
                    let qn = e.name();
                    let tag: &str = qn.as_ref();
                    match tag {
                        "w:tblStyleRowBandSize" => {
                            if let Some(v) =
                                parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                            {
                                cur.row_band = v;
                            }
                        }
                        "w:tblStyleColBandSize" => {
                            if let Some(v) =
                                parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                            {
                                cur.col_band = v;
                            }
                        }
                        "w:shd" if !cur_cond_type.is_empty() => {
                            if let Some(f) = parse_attr(e, "fill") {
                                let clean = f.trim().trim_start_matches('#');
                                if clean.len() == 6 && clean.chars().all(|c| c.is_ascii_hexdigit())
                                {
                                    let hx = format!("#{}", clean.to_ascii_uppercase());
                                    match cur_cond_type.as_str() {
                                        "firstRow" => cur.header_fill_hex = hx,
                                        "band1Horz" => cur.band_fill_hex = hx,
                                        "lastRow" => cur.last_row_fill_hex = hx,
                                        _ => {}
                                    }
                                }
                            }
                        }
                        "w:b"
                            if cur_cond_type == "firstCol"
                                && parse_attr(e, "val").as_deref() != Some("0") =>
                        {
                            cur.first_col_bold = true;
                        }
                        _ => {}
                    }
                }
            }
            Ok(Event::End(ref e)) => {
                let qn = e.name();
                let tag: &str = qn.as_ref();
                if tag == "w:tblStylePr" {
                    cur_cond_type.clear();
                } else if tag == "w:style" {
                    if let Some(sid) = cur_id.take() {
                        if cur.row_band >= 1
                            || cur.col_band >= 1
                            || !cur.header_fill_hex.is_empty()
                            || !cur.band_fill_hex.is_empty()
                            || !cur.last_row_fill_hex.is_empty()
                            || cur.first_col_bold
                        {
                            out.insert(sid, cur.clone());
                        }
                    }
                    cur = ParsedTableStyleMeta::default();
                    cur_cond_type.clear();
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

pub fn read_docx_bytes(bytes: &[u8]) -> Result<WordDocumentModel, String> {
    let cur = Cursor::new(bytes);
    let mut archive = ZipArchive::new(cur).map_err(|e| format!("Invalid DOCX zip: {e}"))?;

    let (rels, hyperlink_rids) = read_zip_text(&mut archive, "word/_rels/document.xml.rels")
        .map(|s| parse_rels_full(&s))
        .unwrap_or_default();

    let mut doc = WordDocumentModel::default();
    if let Some(core_xml) = read_zip_text(&mut archive, "docProps/core.xml") {
        let cp = parse_core_props(&core_xml);
        doc.doc_title = cp.title;
        doc.doc_author = cp.author;
        doc.doc_subject = cp.subject;
        doc.doc_keywords = cp.keywords;
        doc.doc_category = cp.category;
        doc.doc_description = cp.description;
        doc.doc_status = cp.status;
        doc.doc_last_modified_by = cp.last_modified_by;
        doc.doc_revision = cp.revision;
        doc.doc_created_utc = cp.created_utc;
        doc.doc_modified_utc = cp.modified_utc;
        doc.doc_language = cp.language;
    }
    if let Some(app_xml) = read_zip_text(&mut archive, "docProps/app.xml") {
        let mut ar = Reader::from_str(&app_xml);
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
                            "Company" => doc.doc_company = cur_txt.trim().to_string(),
                            "Manager" => doc.doc_manager = cur_txt.trim().to_string(),
                            "HyperlinkBase" => doc.doc_hyperlink_base = cur_txt.trim().to_string(),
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
    if let Some(custom_xml) = read_zip_text(&mut archive, "docProps/custom.xml") {
        let (wm, cprops) = parse_custom_properties(&custom_xml);
        doc.watermark = wm;
        doc.custom_props = cprops;
    }
    let settings_rels_map: HashMap<String, String> =
        if let Some(srels_xml) = read_zip_text(&mut archive, "word/_rels/settings.xml.rels") {
            let mut map = HashMap::new();
            let mut rr = Reader::from_str(&srels_xml);
            loop {
                match rr.read_event() {
                    Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                        if e.name().as_ref() == "Relationship" {
                            if let (Some(id), Some(tgt)) =
                                (parse_attr(e, "Id"), parse_attr(e, "Target"))
                            {
                                map.insert(id, tgt);
                            }
                        }
                    }
                    Ok(Event::Eof) | Err(_) => break,
                    _ => {}
                }
            }
            map
        } else {
            HashMap::new()
        };
    if let Some(settings_xml) = read_zip_text(&mut archive, "word/settings.xml") {
        if settings_xml.contains("<w:trackRevisions") {
            doc.track_changes = true;
        }
        if settings_xml.contains("<w:evenAndOddHeaders") {
            doc.different_odd_even = true;
        }
        if settings_xml.contains("<w:mirrorMargins") {
            doc.mirror_margins = true;
        }
        if settings_xml.contains("<w:autoHyphenation")
            && !settings_xml.contains(r#"autoHyphenation w:val="0""#)
            && !settings_xml.contains(r#"autoHyphenation w:val="false""#)
        {
            doc.auto_hyphenation = true;
        }
        {
            let mut sr = Reader::from_str(&settings_xml);
            let mut in_settings_fn_pr = false;
            let mut in_settings_en_pr = false;
            loop {
                match sr.read_event() {
                    Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                        let qn = e.name();
                        match qn.as_ref() {
                            "w:footnotePr" => {
                                in_settings_fn_pr = true;
                            }
                            "w:endnotePr" => {
                                in_settings_en_pr = true;
                            }
                            "w:pos" if in_settings_fn_pr => {
                                if let Some(v) = parse_attr(e, "val") {
                                    let c = v.trim();
                                    if matches!(
                                        c,
                                        "pageBottom" | "beneathText" | "sectEnd" | "docEnd"
                                    ) {
                                        doc.footnote_pos = c.to_string();
                                    }
                                }
                            }
                            "w:pos" if in_settings_en_pr => {
                                if let Some(v) = parse_attr(e, "val") {
                                    let c = v.trim();
                                    if matches!(c, "sectEnd" | "docEnd") {
                                        doc.endnote_pos = c.to_string();
                                    }
                                }
                            }
                            "w:numFmt" if in_settings_en_pr => {
                                if let Some(v) = parse_attr(e, "val") {
                                    let norm = normalize_footnote_num_fmt(&v);
                                    if !norm.is_empty() {
                                        doc.endnote_num_fmt = norm.to_string();
                                    }
                                }
                            }
                            "w:numStart" if in_settings_fn_pr => {
                                if let Some(v) =
                                    parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                                {
                                    if v >= 1 {
                                        doc.footnote_num_start = v;
                                    }
                                }
                            }
                            "w:numStart" if in_settings_en_pr => {
                                if let Some(v) =
                                    parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                                {
                                    if v >= 1 {
                                        doc.endnote_num_start = v;
                                    }
                                }
                            }
                            "w:numRestart" if in_settings_fn_pr => {
                                if let Some(v) = parse_attr(e, "val") {
                                    let c = v.trim();
                                    if matches!(c, "continuous" | "eachSect" | "eachPage") {
                                        doc.footnote_num_restart = c.to_string();
                                    }
                                }
                            }
                            "w:numRestart" if in_settings_en_pr => {
                                if let Some(v) = parse_attr(e, "val") {
                                    let c = v.trim();
                                    if matches!(c, "continuous" | "eachSect") {
                                        doc.endnote_num_restart = c.to_string();
                                    }
                                }
                            }
                            "w:hyphenationZone" => {
                                if let Some(v) =
                                    parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                                {
                                    if v > 0 {
                                        doc.hyphenation_zone_twips = v;
                                    }
                                }
                            }
                            "w:defaultTabStop" => {
                                if let Some(v) =
                                    parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                                {
                                    if v > 0 && v != 720 {
                                        doc.default_tab_stop_twips = v;
                                    }
                                }
                            }
                            "w:writeProtection" => {
                                if let Some(v) = parse_attr(e, "recommended") {
                                    if v == "1" || v.eq_ignore_ascii_case("true") {
                                        doc.read_only_recommended = true;
                                    }
                                }
                            }
                            "w:bookFoldPrinting" => {
                                doc.book_fold_printing =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:bookFoldPrintingSheets" => {
                                if let Some(v) =
                                    parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                                {
                                    if v > 0 {
                                        doc.book_fold_sheets = v;
                                    }
                                }
                            }
                            "w:gutterAtTop" => {
                                doc.gutter_at_top = parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:consecutiveHyphenLimit" => {
                                if let Some(v) =
                                    parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                                {
                                    if v > 0 {
                                        doc.consecutive_hyphen_limit = v;
                                    }
                                }
                            }
                            "w:doNotHyphenateCaps" => {
                                doc.do_not_hyphenate_caps =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:updateFields" => {
                                if let Some(v) = parse_attr(e, "val") {
                                    if v == "1" || v.eq_ignore_ascii_case("true") {
                                        doc.update_fields_on_open = true;
                                    }
                                }
                            }
                            "w:hideSpellingErrors" => {
                                doc.hide_spelling_errors =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:hideGrammaticalErrors" => {
                                doc.hide_grammar_errors =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:view" => {
                                if let Some(v) = parse_attr(e, "val") {
                                    let low = v.trim();
                                    if matches!(
                                        low,
                                        "print" | "web" | "outline" | "normal" | "masterPages"
                                    ) {
                                        doc.view_mode = low.to_string();
                                    }
                                }
                            }
                            "w:zoom" => {
                                if let Some(pct) =
                                    parse_attr(e, "percent").and_then(|s| s.parse::<u32>().ok())
                                {
                                    if pct > 0 && pct != 100 {
                                        doc.zoom_percent = pct.clamp(10, 500);
                                    }
                                }
                                if let Some(zf) = parse_attr(e, "val") {
                                    let clean = zf.trim();
                                    if matches!(clean, "bestFit" | "fullPage" | "textFit") {
                                        doc.zoom_fit = clean.to_string();
                                    }
                                }
                            }
                            "w:doNotTrackMoves" => {
                                doc.do_not_track_moves =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:doNotTrackFormatting" => {
                                doc.do_not_track_formatting =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:noPunctuationKerning" => {
                                doc.no_punctuation_kerning =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:characterSpacingControl" => {
                                if let Some(v) = parse_attr(e, "val") {
                                    let clean = v.trim();
                                    if matches!(
                                        clean,
                                        "doNotCompress"
                                            | "compressPunctuation"
                                            | "compressPunctuationAndJapaneseKana"
                                    ) {
                                        doc.char_spacing_control = clean.to_string();
                                    }
                                }
                            }
                            "w:doNotDisplayPageBoundaries" => {
                                doc.do_not_display_page_boundaries =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:embedTrueTypeFonts" => {
                                doc.embed_truetype_fonts =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:saveSubsetFonts" => {
                                doc.save_subset_fonts =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:bordersDoNotSurroundHeader" => {
                                doc.borders_do_not_surround_header =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:bordersDoNotSurroundFooter" => {
                                doc.borders_do_not_surround_footer =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:revisionView" => {
                                if parse_attr(e, "insDel").as_deref() == Some("0") {
                                    doc.rev_view_hide_ins_del = true;
                                }
                                if parse_attr(e, "formatting").as_deref() == Some("0") {
                                    doc.rev_view_hide_formatting = true;
                                }
                                if parse_attr(e, "comments").as_deref() == Some("0") {
                                    doc.rev_view_hide_comments = true;
                                }
                            }
                            "w:decimalSymbol" => {
                                if let Some(v) = parse_attr(e, "val") {
                                    if !v.is_empty() {
                                        doc.decimal_symbol = v;
                                    }
                                }
                            }
                            "w:listSeparator" => {
                                if let Some(v) = parse_attr(e, "val") {
                                    if !v.is_empty() {
                                        doc.list_separator = v;
                                    }
                                }
                            }
                            "w:removePersonalInformation" => {
                                doc.remove_personal_information =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:removeDateAndTime" => {
                                doc.remove_date_and_time =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:printPostScriptOverText" => {
                                doc.print_postscript_over_text =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:printFormsData" => {
                                doc.print_forms_data = parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:doNotAutoCompressPictures" => {
                                doc.do_not_auto_compress_pictures =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:linkStyles" => {
                                doc.link_styles = parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:printTwoOnOne" => {
                                doc.print_two_on_one = parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:proofState" => {
                                if parse_attr(e, "spelling").as_deref() == Some("clean") {
                                    doc.proof_spelling_clean = true;
                                }
                                if parse_attr(e, "grammar").as_deref() == Some("clean") {
                                    doc.proof_grammar_clean = true;
                                }
                            }
                            "w:drawingGridHorizontalSpacing" => {
                                if let Some(v) =
                                    parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                                {
                                    doc.drawing_grid_h_twips = v;
                                }
                            }
                            "w:drawingGridVerticalSpacing" => {
                                if let Some(v) =
                                    parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                                {
                                    doc.drawing_grid_v_twips = v;
                                }
                            }
                            "w:displayHorizontalDrawingGridEvery" => {
                                if let Some(v) =
                                    parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                                {
                                    doc.display_grid_h_every = v;
                                }
                            }
                            "w:displayVerticalDrawingGridEvery" => {
                                if let Some(v) =
                                    parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                                {
                                    doc.display_grid_v_every = v;
                                }
                            }
                            "w:doNotUseMarginsForDrawingGridOrigin" => {
                                doc.grid_origin_not_margin =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:embedSystemFonts" => {
                                doc.embed_system_fonts =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:bookFoldRevPrinting" => {
                                doc.book_fold_rev_printing =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:drawingGridHorizontalOrigin" => {
                                if let Some(v) =
                                    parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                                {
                                    doc.drawing_grid_h_origin_twips = v;
                                }
                            }
                            "w:drawingGridVerticalOrigin" => {
                                if let Some(v) =
                                    parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                                {
                                    doc.drawing_grid_v_origin_twips = v;
                                }
                            }
                            "w:noLineBreaksBefore" => {
                                if let Some(v) = parse_attr(e, "val") {
                                    if !v.is_empty() {
                                        doc.no_line_breaks_before = v;
                                    }
                                }
                            }
                            "w:noLineBreaksAfter" => {
                                if let Some(v) = parse_attr(e, "val") {
                                    if !v.is_empty() {
                                        doc.no_line_breaks_after = v;
                                    }
                                }
                            }
                            "w:strictFirstAndLastChars" => {
                                doc.strict_first_and_last_chars =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:doNotShadeFormData" => {
                                doc.do_not_shade_form_data =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:saveFormsData" => {
                                doc.save_forms_data = parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:themeFontLang" => {
                                if let Some(v) = parse_attr(e, "val") {
                                    if !v.trim().is_empty() {
                                        doc.theme_font_lang_latin = v.trim().to_string();
                                    }
                                }
                                if let Some(v) = parse_attr(e, "eastAsia") {
                                    if !v.trim().is_empty() {
                                        doc.theme_font_lang_ea = v.trim().to_string();
                                    }
                                }
                                if let Some(v) = parse_attr(e, "bidi") {
                                    if !v.trim().is_empty() {
                                        doc.theme_font_lang_bidi = v.trim().to_string();
                                    }
                                }
                            }
                            "w:styleLockTheme" => {
                                doc.style_lock_theme = parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:styleLockQFSet" => {
                                doc.style_lock_qf_set =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:doNotIncludeSubdocsInStats" => {
                                doc.do_not_include_subdocs_in_stats =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:formsDesign" => {
                                doc.forms_design = parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:alignBordersAndEdges" => {
                                doc.align_borders_and_edges =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:alwaysShowPlaceholderText" => {
                                doc.always_show_placeholder_text =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:clickAndTypeStyle" => {
                                if let Some(v) = parse_attr(e, "val") {
                                    if !v.trim().is_empty() {
                                        doc.click_and_type_style = v.trim().to_string();
                                    }
                                }
                            }
                            "w:defaultTableStyle" => {
                                if let Some(v) = parse_attr(e, "val") {
                                    if !v.trim().is_empty() {
                                        doc.default_table_style = v.trim().to_string();
                                    }
                                }
                            }
                            "w:documentProtection" => {
                                if parse_attr(e, "enforcement").as_deref() != Some("0") {
                                    if let Some(ed) = parse_attr(e, "edit") {
                                        let c = ed.trim();
                                        if matches!(
                                            c,
                                            "readOnly" | "comments" | "trackedChanges" | "forms"
                                        ) {
                                            doc.document_protection_edit = c.to_string();
                                            if c == "readOnly" {
                                                doc.read_only_protection = true;
                                            }
                                        }
                                    }
                                }
                            }
                            "w:compatSetting"
                                if parse_attr(e, "name").as_deref()
                                    == Some("compatibilityMode") =>
                            {
                                if let Some(v) =
                                    parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                                {
                                    if (11..=16).contains(&v) {
                                        doc.compat_mode = v;
                                    }
                                }
                            }
                            "w:docVar" => {
                                if let (Some(nm), Some(val)) =
                                    (parse_attr(e, "name"), parse_attr(e, "val"))
                                {
                                    if !nm.trim().is_empty() {
                                        doc.doc_vars.push((nm, val));
                                    }
                                }
                            }
                            "w:documentType" => {
                                if let Some(v) = parse_attr(e, "val") {
                                    let c = v.trim();
                                    if matches!(c, "letter" | "eMail" | "notSpecified") {
                                        doc.document_type = c.to_string();
                                    }
                                }
                            }
                            "w:savePreviewPicture" => {
                                doc.save_preview_picture =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:autoFormatOverride" => {
                                doc.auto_format_override =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:summaryLength" => {
                                if let Some(v) =
                                    parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                                {
                                    if (1..=100).contains(&v) {
                                        doc.summary_length = v;
                                    }
                                }
                            }
                            "w:doNotValidateAgainstSchema" => {
                                doc.do_not_validate_against_schema =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:saveXmlDataOnly" => {
                                doc.save_xml_data_only =
                                    parse_attr(e, "val").as_deref() != Some("0");
                            }
                            "w:attachedTemplate" => {
                                if let Some(rid) = parse_attr(e, "id") {
                                    if let Some(tgt) = settings_rels_map.get(&rid) {
                                        doc.attached_template = tgt.clone();
                                    }
                                }
                            }
                            "w:rsidRoot" => {
                                if let Some(v) = parse_attr(e, "val") {
                                    let c = v.trim();
                                    if !c.is_empty() {
                                        doc.rsid_root = c.to_ascii_uppercase();
                                    }
                                }
                            }
                            "w:rsid" => {
                                if let Some(v) = parse_attr(e, "val") {
                                    let c = v.trim().to_ascii_uppercase();
                                    if !c.is_empty() && !doc.rsids.contains(&c) {
                                        doc.rsids.push(c);
                                    }
                                }
                            }
                            "w:activeWritingStyle" if doc.active_writing_style_lang.is_empty() => {
                                if let Some(lang) = parse_attr(e, "lang") {
                                    if !lang.trim().is_empty() {
                                        doc.active_writing_style_lang = lang.trim().to_string();
                                    }
                                }
                            }
                            "w:mainDocumentType" => {
                                if let Some(v) = parse_attr(e, "val") {
                                    let c = v.trim();
                                    if matches!(
                                        c,
                                        "formLetters" | "mailingLabels" | "envelopes" | "catalog"
                                    ) {
                                        doc.mail_merge_doc_type = c.to_string();
                                    }
                                }
                            }
                            "w:dataType" => {
                                if let Some(v) = parse_attr(e, "val") {
                                    let c = v.trim();
                                    if matches!(
                                        c,
                                        "textFile" | "spreadsheet" | "database" | "native"
                                    ) {
                                        doc.mail_merge_data_type = c.to_string();
                                    }
                                }
                            }
                            "w:query" => {
                                if let Some(v) = parse_attr(e, "val") {
                                    if !v.trim().is_empty() {
                                        doc.mail_merge_query = v.trim().to_string();
                                    }
                                }
                            }
                            "w:dataSource" => {
                                if let Some(rid) = parse_attr(e, "id") {
                                    if let Some(tgt) = settings_rels_map.get(&rid) {
                                        doc.mail_merge_data_source = tgt.clone();
                                    }
                                }
                            }
                            _ => {}
                        }
                    }
                    Ok(Event::End(ref e)) => match e.name().as_ref() {
                        "w:footnotePr" => in_settings_fn_pr = false,
                        "w:endnotePr" => in_settings_en_pr = false,
                        _ => {}
                    },
                    Ok(Event::Eof) | Err(_) => break,
                    _ => {}
                }
            }
        }
        if settings_xml.contains("<w:documentProtection")
            && settings_xml.contains("readOnly")
            && !settings_xml.contains(r#"enforcement="0""#)
        {
            doc.read_only_protection = true;
        }
        let fn_fmt = parse_footnote_num_fmt_from_xml(&settings_xml);
        if !fn_fmt.is_empty() {
            doc.footnote_num_fmt = fn_fmt;
        }
    }
    // Parse Word 16 Custom XML Data Store parts (customXml/item{N}.xml + itemProps{N}.xml)
    {
        let mut cx_indices: Vec<u32> = Vec::new();
        for i in 0..archive.len() {
            if let Ok(f) = archive.by_index(i) {
                let nm = f.name().to_string();
                if let Some(rest) = nm
                    .strip_prefix("customXml/item")
                    .and_then(|s| s.strip_suffix(".xml"))
                {
                    if let Ok(idx) = rest.parse::<u32>() {
                        cx_indices.push(idx);
                    }
                }
            }
        }
        cx_indices.sort_unstable();
        cx_indices.dedup();
        for idx in cx_indices {
            if let Some(xml_body) = read_zip_text(&mut archive, &format!("customXml/item{idx}.xml"))
            {
                let mut item_id = String::new();
                let mut schema_uri = String::new();
                if let Some(pxml) =
                    read_zip_text(&mut archive, &format!("customXml/itemProps{idx}.xml"))
                {
                    let mut pr = Reader::from_str(&pxml);
                    loop {
                        match pr.read_event() {
                            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                                let qn = e.name();
                                let tag = qn.as_ref();
                                if tag.ends_with("datastoreItem") {
                                    if let Some(v) = parse_attr(e, "itemID") {
                                        item_id = v;
                                    }
                                } else if tag.ends_with("schemaRef") && schema_uri.is_empty() {
                                    if let Some(v) = parse_attr(e, "uri") {
                                        schema_uri = v;
                                    }
                                }
                            }
                            Ok(Event::Eof) | Err(_) => break,
                            _ => {}
                        }
                    }
                }
                doc.custom_xml_parts.push(WordCustomXmlPart {
                    item_id,
                    schema_uri,
                    xml: xml_body,
                });
            }
        }
    }
    // Parse Word 16 Glossary Document Building Blocks (word/glossary/document.xml)
    if let Some(gxml) = read_zip_text(&mut archive, "word/glossary/document.xml") {
        let mut gr = Reader::from_str(&gxml);
        let mut in_dp = false;
        let mut in_dp_pr = false;
        let mut in_dp_cat = false;
        let mut in_dp_body = false;
        let mut in_dp_t = false;
        let mut cur_ge = WordGlossaryEntry::default();
        loop {
            match gr.read_event() {
                Ok(Event::Start(ref e)) => {
                    let qn = e.name();
                    let tag: &str = qn.as_ref();
                    match tag {
                        "w:docPart" => {
                            in_dp = true;
                            in_dp_pr = false;
                            in_dp_cat = false;
                            in_dp_body = false;
                            cur_ge = WordGlossaryEntry::default();
                        }
                        "w:docPartPr" if in_dp => in_dp_pr = true,
                        "w:category" if in_dp_pr => in_dp_cat = true,
                        "w:docPartBody" if in_dp => in_dp_body = true,
                        "w:t" if in_dp_body => in_dp_t = true,
                        _ => {}
                    }
                }
                Ok(Event::Empty(ref e)) => {
                    let qn = e.name();
                    let tag: &str = qn.as_ref();
                    match tag {
                        "w:name" if in_dp_cat => {
                            if let Some(v) = parse_attr(e, "val") {
                                cur_ge.category = v;
                            }
                        }
                        "w:name" if in_dp_pr && !in_dp_cat => {
                            if let Some(v) = parse_attr(e, "val") {
                                cur_ge.name = v;
                            }
                        }
                        "w:gallery" if in_dp_cat => {
                            if let Some(v) = parse_attr(e, "val") {
                                cur_ge.gallery = v;
                            }
                        }
                        "w:guid" if in_dp_pr => {
                            if let Some(v) = parse_attr(e, "val") {
                                cur_ge.guid = v;
                            }
                        }
                        _ => {}
                    }
                }
                Ok(Event::Text(ref e)) => {
                    if in_dp_t {
                        cur_ge.text.push_str(e.as_ref());
                    }
                }
                Ok(Event::End(ref e)) => {
                    let qn = e.name();
                    let tag: &str = qn.as_ref();
                    match tag {
                        "w:t" => in_dp_t = false,
                        "w:category" => in_dp_cat = false,
                        "w:docPartPr" => {
                            in_dp_pr = false;
                            in_dp_cat = false;
                        }
                        "w:docPartBody" => {
                            in_dp_body = false;
                            in_dp_t = false;
                        }
                        "w:docPart" if in_dp => {
                            if !cur_ge.name.is_empty() || !cur_ge.text.is_empty() {
                                doc.glossary_entries.push(cur_ge.clone());
                            }
                            in_dp = false;
                        }
                        _ => {}
                    }
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
    }
    let mut media_rids: HashMap<String, String> = HashMap::new();
    let mut header_rids: HashMap<String, String> = HashMap::new();
    let mut footer_rids: HashMap<String, String> = HashMap::new();
    for (rid, target) in &rels {
        if hyperlink_rids.contains_key(rid) {
            continue;
        }
        let norm = target.trim_start_matches("./").trim_start_matches('/');
        let full = if norm.starts_with("word/") {
            norm.to_string()
        } else {
            format!("word/{norm}")
        };
        if full.starts_with("word/media/") {
            if let Ok(mut mf) = archive.by_name(&full) {
                let mut data = Vec::new();
                if mf.read_to_end(&mut data).is_ok() {
                    let fname = Path::new(&full)
                        .file_name()
                        .and_then(|n| n.to_str())
                        .unwrap_or("image.png")
                        .to_string();
                    doc.media.insert(fname.clone(), B64.encode(data));
                    media_rids.insert(rid.clone(), fname);
                }
            }
        } else if full.contains("header") {
            if let Some(hx) = read_zip_text(&mut archive, &full) {
                if doc.watermark.is_empty() {
                    let vml_wm = parse_vml_watermark(&hx);
                    if !vml_wm.is_empty() {
                        doc.watermark = vml_wm;
                    }
                }
                header_rids.insert(rid.clone(), parse_simple_hf_text(&hx));
            }
        } else if full.contains("footer") {
            if let Some(fx) = read_zip_text(&mut archive, &full) {
                footer_rids.insert(rid.clone(), parse_simple_hf_text(&fx));
            }
        }
    }

    if let Some(cx) = read_zip_text(&mut archive, "word/comments.xml") {
        doc.comments = parse_comments_xml(&cx);
        if let Some(ce) = read_zip_text(&mut archive, "word/commentsExtended.xml") {
            let ext_map = parse_comments_extended_xml(&ce);
            for c in &mut doc.comments {
                if let Some((parent, done)) = ext_map.get(&c.para_id) {
                    c.parent_para_id = parent.clone();
                    c.done = *done;
                }
            }
        }
        if let Some(cids) = read_zip_text(&mut archive, "word/commentsIds.xml") {
            let mut r_cid = Reader::from_str(&cids);
            let mut id_map: HashMap<String, String> = HashMap::new();
            loop {
                match r_cid.read_event() {
                    Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                        if e.name().as_ref().ends_with("commentId") {
                            if let (Some(pid), Some(did)) =
                                (parse_attr(e, "paraId"), parse_attr(e, "durableId"))
                            {
                                id_map.insert(pid, did);
                            }
                        }
                    }
                    Ok(Event::Eof) | Err(_) => break,
                    _ => {}
                }
            }
            for c in &mut doc.comments {
                if let Some(did) = id_map.get(&c.para_id) {
                    c.durable_id = did.clone();
                }
            }
        }
    }
    if let Some(fnx) = read_zip_text(&mut archive, "word/footnotes.xml") {
        doc.footnotes = parse_footnotes_xml(&fnx);
    }
    if let Some(enx) = read_zip_text(&mut archive, "word/endnotes.xml") {
        doc.endnotes = parse_endnotes_xml(&enx);
    }
    let styles_xml = read_zip_text(&mut archive, "word/styles.xml");
    let table_style_bands: HashMap<String, ParsedTableStyleMeta> = styles_xml
        .as_deref()
        .map(parse_table_styles_from_styles_xml)
        .unwrap_or_default();

    let mut doc_xml = read_zip_text(&mut archive, "word/document.xml")
        .ok_or_else(|| "Missing word/document.xml".to_string())?;
    if let Some(styles) = &styles_xml {
        let theme = read_zip_text(&mut archive, "word/theme/theme1.xml");
        if let Some(flat) = word_styles::flatten(&doc_xml, styles, theme.as_deref()) {
            doc_xml = flat;
        }
    }

    let mut r = Reader::from_str(&doc_xml);
    let mut in_table = false;
    let mut in_tbl_pr = false;
    let mut in_tbl_borders = false;
    let mut in_tbl_cell_mar = false;
    let mut in_sect_pr = false;
    let mut in_p_sect_pr = false;
    let mut in_sect_footnote_pr = false;
    let mut in_sect_endnote_pr = false;
    let mut cur_table = WordTable::default();
    let mut cur_row: Vec<WordTableCell> = Vec::new();
    let mut in_cell = false;
    let mut cell_has_paragraph = false;
    let mut in_tc_mar = false;
    let mut cur_cell = WordTableCell::default();

    let mut in_p = false;
    let mut cur_p = WordParagraph::default();
    let mut in_sdt = false;
    let mut sdt_depth: u32 = 0;
    let mut in_repeating_section = false;
    let mut repeating_block_idx: Option<usize> = None;
    let mut cur_sdt_repeating_title = String::new();
    let mut cur_sdt_repeating_disallow = false;
    let mut in_sdt_pr = false;
    let mut in_sdt_dropdown = false;
    let mut cur_sdt_kind = String::new();
    let mut cur_sdt_alias = String::new();
    let mut cur_sdt_tag = String::new();
    let mut cur_sdt_items: Vec<String> = Vec::new();
    let mut cur_sdt_date_fmt = String::new();
    let mut cur_sdt_checked = false;
    let mut cur_sdt_binding_xpath = String::new();
    let mut cur_sdt_binding_prefix = String::new();
    let mut cur_sdt_binding_store_id = String::new();
    let mut cur_sdt_lock = String::new();
    let mut cur_sdt_placeholder_doc_part = String::new();
    let mut cur_sdt_showing_placeholder = false;
    let mut cur_sdt_color = String::new();
    let mut cur_sdt_appearance = String::new();
    let mut in_sdt_placeholder = false;
    let mut in_tbl_grid_change = false;
    let mut in_tr_pr = false;
    let mut in_tr_pr_change = false;
    let mut in_ppr_change = false;
    let mut in_tbl_pr_change = false;
    let mut in_tc_pr_change = false;
    let mut in_sect_pr_change = false;
    let mut in_r = false;
    let mut cur_run = WordRun::default();
    let mut in_ruby = false;
    let mut in_ruby_rt = false;
    let mut in_ruby_base = false;
    let mut cur_ruby_rt = String::new();
    let mut cur_ruby_align = String::new();
    let mut cur_ruby_hps: u32 = 0;
    let mut in_t = false;
    let mut in_doc_instr = false;
    let mut active_field_instr = String::new();
    let mut mc_fallback_depth: u32 = 0;
    let mut in_wps_anchor = false;
    let mut in_wps_txbx = false;
    let mut in_pos_h = false;
    let mut in_pos_v = false;
    let mut in_pos_offset = false;
    let mut cur_txbx = WordTextBox::default();
    let mut cur_txbx_has_wps = false;
    let mut field_phase: u8 = 0; // 0=none, 1=instr, 2=result
    let mut cur_field_ref_target = String::new();
    let mut cur_field_pageref_target = String::new();
    let mut cur_field_doc_kind = String::new();
    let mut cur_fld_simple_kind = String::new();
    let mut cur_field_anchor_hl = String::new();
    let mut in_cols = false;
    let mut rev_mode = String::new();
    let mut rev_author = String::new();
    let mut rev_date = String::new();
    let mut rev_move_name = String::new();
    let mut cur_hyperlink = String::new();
    let mut cur_hyperlink_tooltip = String::new();
    let mut in_ppr = false;
    let mut in_pbdr = false;
    let mut in_tabs = false;
    let mut pbdr_seen_bottom = false;
    let mut pbdr_seen_other = false;
    let mut in_rpr = false;
    let mut in_rpr_change = false;
    let mut in_ff_data = false;
    let mut in_ff_text = false;
    let mut in_ff_checkbox = false;
    let mut in_ff_ddlist = false;
    let mut cur_ff_type = String::new();
    let mut cur_ff_name = String::new();
    let mut cur_ff_default = String::new();
    let mut cur_ff_checked = false;
    let mut cur_ff_options: Vec<String> = Vec::new();
    let mut cur_ff_result_idx: Option<usize> = None;
    let mut cur_ff_result_text = String::new();
    let mut in_w14_glow = false;
    let mut in_w14_text_outline = false;
    let mut in_w14_text_fill = false;
    let mut w14_tf_colors: Vec<String> = Vec::new();
    let mut in_pg_borders = false;
    let mut omath_stack: Vec<OmFrame> = Vec::new();
    let mut in_mt = false;
    let mut comment_block_map: HashMap<u32, usize> = HashMap::new();
    let mut footnote_block_map: HashMap<u32, usize> = HashMap::new();
    let mut endnote_block_map: HashMap<u32, usize> = HashMap::new();

    loop {
        match r.read_event() {
            Ok(Event::Start(ref e)) => {
                let tag = e.name().as_ref().to_string();
                match tag.as_str() {
                    "w:background" => {
                        if let Some(v) = parse_attr(e, "color") {
                            if !v.is_empty() && !v.eq_ignore_ascii_case("auto") {
                                doc.page_color = format!("#{v}");
                            }
                        }
                    }
                    "a:blip" if in_r => {
                        if let Some(rid) = parse_attr(e, "embed") {
                            if let Some(fname) = media_rids.get(&rid) {
                                cur_run.image_name = fname.clone();
                            }
                        }
                        // A floating picture has its size on the anchor
                        if in_wps_anchor && cur_run.image_width_px == 0 {
                            cur_run.image_width_px = (cur_txbx.w_pt * 96.0 / 72.0).round() as u32;
                            cur_run.image_height_px = (cur_txbx.h_pt * 96.0 / 72.0).round() as u32;
                        }
                    }
                    "mc:Fallback" => {
                        mc_fallback_depth = mc_fallback_depth.saturating_add(1);
                    }
                    "wp:anchor" if mc_fallback_depth == 0 => {
                        in_wps_anchor = true;
                        cur_txbx = WordTextBox {
                            block_index: doc.blocks.len(),
                            ..Default::default()
                        };
                        cur_txbx_has_wps = false;
                    }
                    "wp:positionH" if in_wps_anchor && mc_fallback_depth == 0 => in_pos_h = true,
                    "wp:positionV" if in_wps_anchor && mc_fallback_depth == 0 => in_pos_v = true,
                    "wp:posOffset" if in_wps_anchor && mc_fallback_depth == 0 => {
                        in_pos_offset = true
                    }
                    "wps:wsp" if in_wps_anchor && mc_fallback_depth == 0 => cur_txbx_has_wps = true,
                    "wps:txbx" if in_wps_anchor && mc_fallback_depth == 0 => in_wps_txbx = true,
                    "w:tbl" if mc_fallback_depth == 0 => {
                        in_table = true;
                        in_tbl_pr = false;
                        in_tbl_grid_change = false;
                        in_tr_pr = false;
                        in_tr_pr_change = false;
                        cur_table = WordTable::default();
                    }
                    "w:tblGridChange" if in_table && !in_cell => {
                        in_tbl_grid_change = true;
                    }
                    "w:trPr" if in_table && !in_cell && !in_tr_pr_change => {
                        in_tr_pr = true;
                    }
                    "w:trPrChange" if in_tr_pr => {
                        in_tr_pr_change = true;
                        in_tr_pr = false;
                        cur_table.row_revisions.push(WordTableRowRevision {
                            row_index: cur_table.rows.len(),
                            kind: "trPrChange".to_string(),
                            author: parse_attr(e, "author").unwrap_or_default(),
                            date: parse_attr(e, "date").unwrap_or_default(),
                        });
                    }
                    "w:tblPr" if in_table && !in_tbl_pr_change => in_tbl_pr = true,
                    "w:tblPrChange" if in_tbl_pr => {
                        in_tbl_pr_change = true;
                        in_tbl_pr = false;
                        cur_table.tbl_pr_change_author =
                            parse_attr(e, "author").unwrap_or_default();
                        cur_table.tbl_pr_change_date = parse_attr(e, "date").unwrap_or_default();
                    }
                    "w:tcPrChange" if in_cell => {
                        in_tc_pr_change = true;
                        cur_cell.tc_pr_change_author = parse_attr(e, "author").unwrap_or_default();
                        cur_cell.tc_pr_change_date = parse_attr(e, "date").unwrap_or_default();
                    }
                    "w:tblBorders" if in_tbl_pr => in_tbl_borders = true,
                    "w:tblCellMar" if in_tbl_pr => in_tbl_cell_mar = true,
                    "w:sectPr" if !in_sect_pr_change => {
                        in_sect_pr = true;
                        if in_ppr && in_p {
                            in_p_sect_pr = true;
                            if cur_p.section_break.is_empty() {
                                cur_p.section_break = "nextPage".to_string();
                            }
                        }
                    }
                    "w:sectPrChange" if in_sect_pr => {
                        in_sect_pr_change = true;
                        in_sect_pr = false;
                        doc.page_setup.sect_pr_change_author =
                            parse_attr(e, "author").unwrap_or_default();
                        doc.page_setup.sect_pr_change_date =
                            parse_attr(e, "date").unwrap_or_default();
                    }
                    "w:footnotePr" if !in_p && !in_table => in_sect_footnote_pr = true,
                    "w:endnotePr" if !in_p && !in_table => in_sect_endnote_pr = true,
                    "w:tr" if in_table => cur_row = Vec::new(),
                    "w:tblHeader" if in_table => cur_table.header_row = true,
                    "w:tc" if in_table => {
                        in_cell = true;
                        cell_has_paragraph = false;
                        in_tc_mar = false;
                        cur_cell = WordTableCell::default();
                    }
                    "w:tcMar" if in_cell => in_tc_mar = true,
                    "w:sdt" if !in_table => {
                        sdt_depth += 1;
                        in_sdt = true;
                        in_sdt_pr = false;
                        if sdt_depth == 1 {
                            in_sdt_dropdown = false;
                            in_repeating_section = false;
                            repeating_block_idx = None;
                            cur_sdt_kind.clear();
                            cur_sdt_alias.clear();
                            cur_sdt_tag.clear();
                            cur_sdt_items.clear();
                            cur_sdt_date_fmt.clear();
                            cur_sdt_checked = false;
                            cur_sdt_binding_xpath.clear();
                            cur_sdt_binding_prefix.clear();
                            cur_sdt_binding_store_id.clear();
                            cur_sdt_lock.clear();
                            cur_sdt_placeholder_doc_part.clear();
                            cur_sdt_showing_placeholder = false;
                            cur_sdt_color.clear();
                            cur_sdt_appearance.clear();
                            cur_sdt_repeating_title.clear();
                            cur_sdt_repeating_disallow = false;
                            in_sdt_placeholder = false;
                        }
                    }
                    "w:sdtPr" if in_sdt => in_sdt_pr = true,
                    "w15:repeatingSection" if in_sdt_pr => {
                        cur_sdt_kind = "repeating_section".to_string();
                        in_repeating_section = true;
                    }
                    "w15:sectionTitle" if in_sdt_pr => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_sdt_repeating_title = v;
                        }
                    }
                    "w15:doNotAllowInsertDeleteSection" if in_sdt_pr => {
                        let v = parse_attr(e, "val").unwrap_or_else(|| "1".to_string());
                        cur_sdt_repeating_disallow = v != "0" && !v.eq_ignore_ascii_case("false");
                    }
                    "w:picture" if in_sdt_pr => {
                        cur_sdt_kind = "picture".to_string();
                    }
                    "w:citation" if in_sdt_pr => {
                        cur_sdt_kind = "citation".to_string();
                    }
                    "w:bibliography" if in_sdt_pr => {
                        cur_sdt_kind = "bibliography".to_string();
                    }
                    "w:placeholder" if in_sdt_pr => in_sdt_placeholder = true,
                    "w:docPart" if in_sdt_placeholder => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_sdt_placeholder_doc_part = v;
                        }
                    }
                    "w:lock" if in_sdt_pr => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_sdt_lock = v;
                        }
                    }
                    "w:showingPlcHdr" if in_sdt_pr => {
                        cur_sdt_showing_placeholder = true;
                    }
                    "w15:color" if in_sdt_pr => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_sdt_color = format!(
                                "#{}",
                                v.trim().trim_start_matches('#').to_ascii_uppercase()
                            );
                        }
                    }
                    "w15:appearance" if in_sdt_pr => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_sdt_appearance = v;
                        }
                    }
                    "w:richText" if in_sdt_pr => {
                        cur_sdt_kind = "richtext".to_string();
                    }
                    "w15:repeatingSection" if in_sdt_pr => {
                        cur_sdt_kind = "repeating_section".to_string();
                        in_repeating_section = true;
                    }
                    "w15:sectionTitle" if in_sdt_pr => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_sdt_repeating_title = v;
                        }
                    }
                    "w15:doNotAllowInsertDeleteSection" if in_sdt_pr => {
                        let v = parse_attr(e, "val").unwrap_or_else(|| "1".to_string());
                        cur_sdt_repeating_disallow = v != "0" && !v.eq_ignore_ascii_case("false");
                    }
                    "w:picture" if in_sdt_pr => {
                        cur_sdt_kind = "picture".to_string();
                    }
                    "w:citation" if in_sdt_pr => {
                        cur_sdt_kind = "citation".to_string();
                    }
                    "w:bibliography" if in_sdt_pr => {
                        cur_sdt_kind = "bibliography".to_string();
                    }
                    "w:dropDownList" if in_sdt_pr => {
                        in_sdt_dropdown = true;
                        cur_sdt_kind = "dropdown".to_string();
                    }
                    "w:comboBox" if in_sdt_pr => {
                        in_sdt_dropdown = true;
                        cur_sdt_kind = "combobox".to_string();
                    }
                    "w:dataBinding" if in_sdt_pr => {
                        cur_sdt_binding_xpath = parse_attr(e, "xpath").unwrap_or_default();
                        cur_sdt_binding_prefix =
                            parse_attr(e, "prefixMappings").unwrap_or_default();
                        cur_sdt_binding_store_id = parse_attr(e, "storeItemID").unwrap_or_default();
                        if cur_sdt_kind.is_empty() {
                            cur_sdt_kind = "text".to_string();
                        }
                    }
                    "w:date" if in_sdt_pr => {
                        cur_sdt_kind = "date".to_string();
                    }
                    "w14:checkbox" if in_sdt_pr => {
                        cur_sdt_kind = "checkbox".to_string();
                    }
                    "w:p" if in_cell && !in_wps_txbx && mc_fallback_depth == 0 => {
                        if cell_has_paragraph {
                            cur_cell.text.push('\n');
                        }
                        cell_has_paragraph = true;
                    }
                    "w:p" if !in_table && !in_wps_txbx && mc_fallback_depth == 0 => {
                        in_p = true;
                        cur_p = WordParagraph::default();
                        if in_sdt
                            && (!cur_sdt_kind.is_empty()
                                || !cur_sdt_binding_xpath.is_empty()
                                || !cur_sdt_lock.is_empty()
                                || !cur_sdt_placeholder_doc_part.is_empty()
                                || cur_sdt_showing_placeholder
                                || !cur_sdt_color.is_empty()
                                || !cur_sdt_appearance.is_empty())
                        {
                            cur_p.sdt_kind = if cur_sdt_kind.is_empty() {
                                if !cur_sdt_lock.is_empty()
                                    || !cur_sdt_placeholder_doc_part.is_empty()
                                    || cur_sdt_showing_placeholder
                                    || !cur_sdt_color.is_empty()
                                    || !cur_sdt_appearance.is_empty()
                                {
                                    "richtext".to_string()
                                } else {
                                    "text".to_string()
                                }
                            } else {
                                std::mem::take(&mut cur_sdt_kind)
                            };
                            cur_p.sdt_alias = std::mem::take(&mut cur_sdt_alias);
                            cur_p.sdt_tag = std::mem::take(&mut cur_sdt_tag);
                            cur_p.sdt_items = std::mem::take(&mut cur_sdt_items);
                            cur_p.sdt_date_format = std::mem::take(&mut cur_sdt_date_fmt);
                            cur_p.sdt_checked = cur_sdt_checked;
                            cur_p.sdt_binding_xpath = std::mem::take(&mut cur_sdt_binding_xpath);
                            cur_p.sdt_binding_prefix = std::mem::take(&mut cur_sdt_binding_prefix);
                            cur_p.sdt_binding_store_id =
                                std::mem::take(&mut cur_sdt_binding_store_id);
                            cur_p.sdt_lock = std::mem::take(&mut cur_sdt_lock);
                            cur_p.sdt_placeholder_doc_part =
                                std::mem::take(&mut cur_sdt_placeholder_doc_part);
                            cur_p.sdt_showing_placeholder = cur_sdt_showing_placeholder;
                            cur_p.sdt_color = std::mem::take(&mut cur_sdt_color);
                            cur_p.sdt_appearance = std::mem::take(&mut cur_sdt_appearance);
                            cur_p.sdt_repeating_section_title =
                                std::mem::take(&mut cur_sdt_repeating_title);
                            cur_p.sdt_repeating_disallow_insert_delete = cur_sdt_repeating_disallow;
                        }
                    }
                    "w:pPr" if in_p && !in_ppr_change => in_ppr = true,
                    "w15:collapsed" if in_ppr => {
                        cur_p.collapsed = parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "w:numberingChange" if in_ppr => {
                        cur_p.numbering_change_author = parse_attr(e, "author").unwrap_or_default();
                        cur_p.numbering_change_date = parse_attr(e, "date").unwrap_or_default();
                        cur_p.numbering_change_original =
                            parse_attr(e, "original").unwrap_or_default();
                    }
                    "w:pPrChange" if in_ppr => {
                        in_ppr_change = true;
                        in_ppr = false;
                        cur_p.ppr_change_author = parse_attr(e, "author").unwrap_or_default();
                        cur_p.ppr_change_date = parse_attr(e, "date").unwrap_or_default();
                    }
                    "w:pBdr" if in_ppr => {
                        in_pbdr = true;
                        pbdr_seen_bottom = false;
                        pbdr_seen_other = false;
                    }
                    "w:tabs" if in_ppr => in_tabs = true,
                    "w:pgBorders" => {
                        in_pg_borders = true;
                        if let Some(of) = parse_attr(e, "offsetFrom") {
                            let clean = of.trim();
                            if matches!(clean, "page" | "text") {
                                doc.page_setup.page_border_offset_from = clean.to_string();
                            }
                        }
                        if let Some(zo) = parse_attr(e, "zOrder") {
                            let clean = zo.trim();
                            if matches!(clean, "front" | "back") {
                                doc.page_setup.page_border_z_order = clean.to_string();
                            }
                        }
                        if let Some(dp) = parse_attr(e, "display") {
                            let clean = dp.trim();
                            if matches!(clean, "allPages" | "firstPage" | "notFirstPage") {
                                doc.page_setup.page_border_display = clean.to_string();
                            }
                        }
                    }
                    "w:hyperlink" if in_p => {
                        cur_hyperlink_tooltip = parse_attr(e, "tooltip").unwrap_or_default();
                        if let Some(anc) = parse_attr(e, "anchor") {
                            if !anc.trim().is_empty() {
                                cur_hyperlink = format!("#{}", anc.trim());
                            }
                        } else if let Some(rid) = parse_attr(e, "id") {
                            if let Some(url) = hyperlink_rids.get(&rid) {
                                cur_hyperlink = url.clone();
                            }
                        }
                    }
                    "w:fldSimple" if in_p => {
                        if let Some(instr) = parse_attr(e, "instr") {
                            let kind = parse_seq_caption_kind(&instr);
                            if !kind.is_empty() {
                                cur_p.caption_kind = kind;
                            }
                            if let Some(dk) = parse_doc_field_kind(&instr) {
                                cur_fld_simple_kind = dk;
                            }
                        }
                    }
                    "w:cols" => {
                        in_cols = true;
                        if in_p_sect_pr {
                            if let Some(v) =
                                parse_attr(e, "num").and_then(|s| s.parse::<u32>().ok())
                            {
                                cur_p.section_columns = v.max(1);
                            }
                        } else {
                            doc.page_setup.column_widths_twips.clear();
                            if let Some(v) =
                                parse_attr(e, "num").and_then(|s| s.parse::<u32>().ok())
                            {
                                doc.page_setup.columns = v.max(1);
                            }
                            if let Some(sep) = parse_attr(e, "sep") {
                                doc.page_setup.column_line_between =
                                    sep == "1" || sep.eq_ignore_ascii_case("true");
                            }
                            if let Some(sp) =
                                parse_attr(e, "space").and_then(|s| s.parse::<u32>().ok())
                            {
                                if sp > 0 && sp != 720 {
                                    doc.page_setup.column_space_twips = sp;
                                }
                            }
                        }
                    }
                    "w:ins" if in_tr_pr && !in_tr_pr_change => {
                        cur_table.row_revisions.push(WordTableRowRevision {
                            row_index: cur_table.rows.len(),
                            kind: "ins".to_string(),
                            author: parse_attr(e, "author").unwrap_or_default(),
                            date: parse_attr(e, "date").unwrap_or_default(),
                        });
                    }
                    "w:del" if in_tr_pr && !in_tr_pr_change => {
                        cur_table.row_revisions.push(WordTableRowRevision {
                            row_index: cur_table.rows.len(),
                            kind: "del".to_string(),
                            author: parse_attr(e, "author").unwrap_or_default(),
                            date: parse_attr(e, "date").unwrap_or_default(),
                        });
                    }
                    "w:ins" => {
                        rev_mode = "ins".to_string();
                        rev_author = parse_attr(e, "author").unwrap_or_default();
                        rev_date = parse_attr(e, "date").unwrap_or_default();
                    }
                    "w:del" => {
                        rev_mode = "del".to_string();
                        rev_author = parse_attr(e, "author").unwrap_or_default();
                        rev_date = parse_attr(e, "date").unwrap_or_default();
                    }
                    "w:moveFrom" => {
                        rev_mode = "moveFrom".to_string();
                        rev_author = parse_attr(e, "author").unwrap_or_default();
                        rev_date = parse_attr(e, "date").unwrap_or_default();
                    }
                    "w:moveTo" => {
                        rev_mode = "moveTo".to_string();
                        rev_author = parse_attr(e, "author").unwrap_or_default();
                        rev_date = parse_attr(e, "date").unwrap_or_default();
                    }
                    "w:moveFromRangeStart" | "w:moveToRangeStart" => {
                        if let Some(nm) = parse_attr(e, "name") {
                            rev_move_name = nm;
                        }
                    }
                    "w:moveFromRangeEnd" | "w:moveToRangeEnd" => {
                        rev_move_name.clear();
                    }
                    "w:r" if !in_wps_txbx && mc_fallback_depth == 0 => {
                        in_r = true;
                        let hl = if !cur_hyperlink.is_empty() {
                            cur_hyperlink.clone()
                        } else if field_phase == 2 && !cur_field_anchor_hl.is_empty() {
                            cur_field_anchor_hl.clone()
                        } else {
                            String::new()
                        };
                        let rref = if field_phase == 2 && !cur_field_ref_target.is_empty() {
                            cur_field_ref_target.clone()
                        } else {
                            String::new()
                        };
                        let rpageref = if field_phase == 2 && !cur_field_pageref_target.is_empty() {
                            cur_field_pageref_target.clone()
                        } else {
                            String::new()
                        };
                        let rdocfield = if !cur_fld_simple_kind.is_empty() {
                            cur_fld_simple_kind.clone()
                        } else if field_phase == 2 && !cur_field_doc_kind.is_empty() {
                            cur_field_doc_kind.clone()
                        } else {
                            String::new()
                        };
                        cur_run = WordRun {
                            revision: rev_mode.clone(),
                            revision_author: if rev_mode.is_empty() {
                                String::new()
                            } else {
                                rev_author.clone()
                            },
                            revision_date: if rev_mode.is_empty() {
                                String::new()
                            } else {
                                rev_date.clone()
                            },
                            move_group_name: if matches!(rev_mode.as_str(), "moveFrom" | "moveTo") {
                                rev_move_name.clone()
                            } else {
                                String::new()
                            },
                            hyperlink: hl,
                            hyperlink_tooltip: if !cur_hyperlink.is_empty() {
                                cur_hyperlink_tooltip.clone()
                            } else {
                                String::new()
                            },
                            ref_target: rref,
                            pageref_target: rpageref,
                            doc_field: rdocfield,
                            ..Default::default()
                        };
                    }
                    "w:rPr" if in_r && !in_rpr_change => {
                        in_rpr = true;
                        in_w14_glow = false;
                        in_w14_text_outline = false;
                        in_w14_text_fill = false;
                        w14_tf_colors.clear();
                    }
                    "w:rPrChange" if in_rpr => {
                        in_rpr_change = true;
                        in_rpr = false;
                        cur_run.rpr_change_author = parse_attr(e, "author").unwrap_or_default();
                        cur_run.rpr_change_date = parse_attr(e, "date").unwrap_or_default();
                    }
                    "w:fldChar" if in_r && in_p => match parse_attr(e, "fldCharType").as_deref() {
                        Some("begin") => {
                            field_phase = 1;
                            active_field_instr.clear();
                            cur_field_ref_target.clear();
                            cur_field_pageref_target.clear();
                            cur_field_doc_kind.clear();
                            cur_field_anchor_hl.clear();
                            cur_ff_type.clear();
                            cur_ff_name.clear();
                            cur_ff_default.clear();
                            cur_ff_checked = false;
                            cur_ff_options.clear();
                            cur_ff_result_idx = None;
                            cur_ff_result_text.clear();
                        }
                        Some("separate") => {
                            field_phase = 2;
                        }
                        Some("end") => {
                            field_phase = 0;
                            active_field_instr.clear();
                        }
                        _ => {}
                    },
                    "w:ffData" if in_r && in_p => {
                        in_ff_data = true;
                    }
                    "w:name" if in_ff_data => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_ff_name = v;
                        }
                    }
                    "w:textInput" if in_ff_data => {
                        cur_ff_type = "text".into();
                        in_ff_text = true;
                    }
                    "w:checkBox" if in_ff_data => {
                        cur_ff_type = "checkbox".into();
                        in_ff_checkbox = true;
                    }
                    "w:ddList" if in_ff_data => {
                        cur_ff_type = "dropdown".into();
                        in_ff_ddlist = true;
                    }
                    "w:default" if in_ff_data => {
                        if in_ff_text {
                            if let Some(v) = parse_attr(e, "val") {
                                cur_ff_default = v;
                            }
                        } else if in_ff_ddlist && cur_ff_result_idx.is_none() {
                            cur_ff_result_idx =
                                parse_attr(e, "val").and_then(|s| s.parse::<usize>().ok());
                        }
                    }
                    "w:checked" if in_ff_data && in_ff_checkbox => {
                        cur_ff_checked = parse_attr(e, "val")
                            .map(|v| v != "0" && !v.eq_ignore_ascii_case("false"))
                            .unwrap_or(true);
                    }
                    "w:result" if in_ff_data && in_ff_ddlist => {
                        cur_ff_result_idx =
                            parse_attr(e, "val").and_then(|s| s.parse::<usize>().ok());
                    }
                    "w:listEntry" if in_ff_data && in_ff_ddlist => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_ff_options.push(v);
                        }
                    }
                    "w:softHyphen" if in_r => {
                        cur_run.soft_hyphen = true;
                    }
                    "w14:glow" if in_rpr => {
                        in_w14_glow = true;
                        if let Some(rad) = parse_attr(e, "rad").and_then(|s| s.parse::<f64>().ok())
                        {
                            cur_run.glow_radius_pt = (rad / 12700.0 * 100.0).round() / 100.0;
                        }
                    }
                    "w14:textOutline" if in_rpr => {
                        in_w14_text_outline = true;
                        if let Some(w_emu) = parse_attr(e, "w").and_then(|s| s.parse::<f64>().ok())
                        {
                            cur_run.text_outline_pt = (w_emu / 12700.0 * 100.0).round() / 100.0;
                        }
                    }
                    "w14:textFill" if in_rpr => {
                        in_w14_text_fill = true;
                        w14_tf_colors.clear();
                    }
                    "w14:reflection" if in_rpr => {
                        cur_run.reflection = true;
                        if let Some(br) =
                            parse_attr(e, "blurRad").and_then(|s| s.parse::<f64>().ok())
                        {
                            cur_run.reflection_blur_pt = (br / 12700.0 * 100.0).round() / 100.0;
                        }
                        if let Some(dt) = parse_attr(e, "dist").and_then(|s| s.parse::<f64>().ok())
                        {
                            cur_run.reflection_distance_pt = (dt / 12700.0 * 100.0).round() / 100.0;
                        }
                        if let Some(sa) = parse_attr(e, "stA").and_then(|s| s.parse::<f64>().ok()) {
                            cur_run.reflection_alpha_pct =
                                (sa / 1000.0).round().clamp(1.0, 100.0) as u32;
                        }
                    }
                    "w14:shadow" if in_rpr => {
                        cur_run.text_shadow_w14 = true;
                    }
                    "w14:cntxtAlts" if in_rpr => {
                        cur_run.contextual_alternates = true;
                    }
                    "w14:srgbClr"
                        if in_rpr && (in_w14_glow || in_w14_text_outline || in_w14_text_fill) =>
                    {
                        if let Some(v) = parse_attr(e, "val") {
                            let clean = v.trim().trim_start_matches('#');
                            if !clean.is_empty() {
                                let hex = format!("#{}", clean.to_ascii_uppercase());
                                if in_w14_glow {
                                    cur_run.glow_color = hex;
                                } else if in_w14_text_outline {
                                    cur_run.text_outline_color = hex;
                                } else if in_w14_text_fill {
                                    w14_tf_colors.push(hex);
                                }
                            }
                        }
                    }
                    "w:t" | "w:delText" if in_r || in_cell => in_t = true,
                    "w:instrText" if in_r && in_p => in_doc_instr = true,
                    "w:ruby" if in_p => {
                        in_ruby = true;
                        in_ruby_rt = false;
                        in_ruby_base = false;
                        cur_ruby_rt.clear();
                        cur_ruby_align.clear();
                        cur_ruby_hps = 0;
                    }
                    "w:rt" if in_ruby => in_ruby_rt = true,
                    "w:rubyBase" if in_ruby => in_ruby_base = true,
                    "m:oMath" if in_p => {
                        omath_stack.clear();
                        omath_stack.push(OmFrame::Root(String::new()));
                    }
                    "m:f" if !omath_stack.is_empty() => {
                        omath_stack.push(OmFrame::Frac {
                            num: String::new(),
                            den: String::new(),
                            slot: 0,
                        });
                    }
                    "m:num" if !omath_stack.is_empty() => {
                        if let Some(OmFrame::Frac { slot, .. }) = omath_stack.last_mut() {
                            *slot = 1;
                        }
                    }
                    "m:den" if !omath_stack.is_empty() => {
                        if let Some(OmFrame::Frac { slot, .. }) = omath_stack.last_mut() {
                            *slot = 2;
                        }
                    }
                    "m:sSup" if !omath_stack.is_empty() => {
                        omath_stack.push(OmFrame::Sup {
                            base: String::new(),
                            sup: String::new(),
                            slot: 0,
                        });
                    }
                    "m:sSub" if !omath_stack.is_empty() => {
                        omath_stack.push(OmFrame::Sub {
                            base: String::new(),
                            sub: String::new(),
                            slot: 0,
                        });
                    }
                    "m:rad" if !omath_stack.is_empty() => {
                        omath_stack.push(OmFrame::Rad {
                            body: String::new(),
                            in_e: false,
                        });
                    }
                    "m:e" if !omath_stack.is_empty() => match omath_stack.last_mut() {
                        Some(OmFrame::Sup { slot, .. }) | Some(OmFrame::Sub { slot, .. }) => {
                            *slot = 1
                        }
                        Some(OmFrame::Rad { in_e, .. }) => *in_e = true,
                        _ => {}
                    },
                    "m:sup" if !omath_stack.is_empty() => {
                        if let Some(OmFrame::Sup { slot, .. }) = omath_stack.last_mut() {
                            *slot = 2;
                        }
                    }
                    "m:sub" if !omath_stack.is_empty() => {
                        if let Some(OmFrame::Sub { slot, .. }) = omath_stack.last_mut() {
                            *slot = 2;
                        }
                    }
                    "m:t" if !omath_stack.is_empty() => in_mt = true,
                    _ => {}
                }
            }
            Ok(Event::Empty(ref e)) => {
                let tag = e.name().as_ref().to_string();
                match tag.as_str() {
                    "w:background" => {
                        if let Some(v) = parse_attr(e, "color") {
                            if !v.is_empty() && !v.eq_ignore_ascii_case("auto") {
                                doc.page_color = format!("#{v}");
                            }
                        }
                    }
                    "w:pStyle" if in_ppr => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_p.style_id = v;
                        }
                    }
                    "w:jc" if in_ppr => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_p.align = v;
                        }
                    }
                    "w:alias" if in_sdt_pr => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_sdt_alias = v;
                        }
                    }
                    "w:tag" if in_sdt_pr => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_sdt_tag = v;
                        }
                    }
                    "w:text" if in_sdt_pr => {
                        if cur_sdt_kind.is_empty() {
                            cur_sdt_kind = "text".to_string();
                        }
                    }
                    "w:richText" if in_sdt_pr => {
                        cur_sdt_kind = "richtext".to_string();
                    }
                    "w15:repeatingSection" if in_sdt_pr => {
                        cur_sdt_kind = "repeating_section".to_string();
                        in_repeating_section = true;
                    }
                    "w15:sectionTitle" if in_sdt_pr => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_sdt_repeating_title = v;
                        }
                    }
                    "w15:doNotAllowInsertDeleteSection" if in_sdt_pr => {
                        let v = parse_attr(e, "val").unwrap_or_else(|| "1".to_string());
                        cur_sdt_repeating_disallow = v != "0" && !v.eq_ignore_ascii_case("false");
                    }
                    "w:picture" if in_sdt_pr => {
                        cur_sdt_kind = "picture".to_string();
                    }
                    "w:citation" if in_sdt_pr => {
                        cur_sdt_kind = "citation".to_string();
                    }
                    "w:bibliography" if in_sdt_pr => {
                        cur_sdt_kind = "bibliography".to_string();
                    }
                    "w:lock" if in_sdt_pr => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_sdt_lock = v;
                        }
                    }
                    "w:docPart" if in_sdt_placeholder => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_sdt_placeholder_doc_part = v;
                        }
                    }
                    "w:showingPlcHdr" if in_sdt_pr => {
                        cur_sdt_showing_placeholder = true;
                    }
                    "w15:color" if in_sdt_pr => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_sdt_color = format!(
                                "#{}",
                                v.trim().trim_start_matches('#').to_ascii_uppercase()
                            );
                        }
                    }
                    "w15:appearance" if in_sdt_pr => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_sdt_appearance = v;
                        }
                    }
                    "w:ins" if in_tr_pr && !in_tr_pr_change => {
                        cur_table.row_revisions.push(WordTableRowRevision {
                            row_index: cur_table.rows.len(),
                            kind: "ins".to_string(),
                            author: parse_attr(e, "author").unwrap_or_default(),
                            date: parse_attr(e, "date").unwrap_or_default(),
                        });
                    }
                    "w:del" if in_tr_pr && !in_tr_pr_change => {
                        cur_table.row_revisions.push(WordTableRowRevision {
                            row_index: cur_table.rows.len(),
                            kind: "del".to_string(),
                            author: parse_attr(e, "author").unwrap_or_default(),
                            date: parse_attr(e, "date").unwrap_or_default(),
                        });
                    }
                    "w:trPrChange" if in_tr_pr => {
                        cur_table.row_revisions.push(WordTableRowRevision {
                            row_index: cur_table.rows.len(),
                            kind: "trPrChange".to_string(),
                            author: parse_attr(e, "author").unwrap_or_default(),
                            date: parse_attr(e, "date").unwrap_or_default(),
                        });
                    }
                    "w:comboBox" if in_sdt_pr => {
                        cur_sdt_kind = "combobox".to_string();
                    }
                    "w:dataBinding" if in_sdt_pr => {
                        cur_sdt_binding_xpath = parse_attr(e, "xpath").unwrap_or_default();
                        cur_sdt_binding_prefix =
                            parse_attr(e, "prefixMappings").unwrap_or_default();
                        cur_sdt_binding_store_id = parse_attr(e, "storeItemID").unwrap_or_default();
                        if cur_sdt_kind.is_empty() {
                            cur_sdt_kind = "text".to_string();
                        }
                    }
                    "w:pPrChange" if in_ppr => {
                        cur_p.ppr_change_author = parse_attr(e, "author").unwrap_or_default();
                        cur_p.ppr_change_date = parse_attr(e, "date").unwrap_or_default();
                    }
                    "w:tblPrChange" if in_tbl_pr => {
                        cur_table.tbl_pr_change_author =
                            parse_attr(e, "author").unwrap_or_default();
                        cur_table.tbl_pr_change_date = parse_attr(e, "date").unwrap_or_default();
                    }
                    "w:tcPrChange" if in_cell => {
                        cur_cell.tc_pr_change_author = parse_attr(e, "author").unwrap_or_default();
                        cur_cell.tc_pr_change_date = parse_attr(e, "date").unwrap_or_default();
                    }
                    "w:sectPrChange" if in_sect_pr => {
                        doc.page_setup.sect_pr_change_author =
                            parse_attr(e, "author").unwrap_or_default();
                        doc.page_setup.sect_pr_change_date =
                            parse_attr(e, "date").unwrap_or_default();
                    }
                    "w:date" if in_sdt_pr => {
                        cur_sdt_kind = "date".to_string();
                    }
                    "w:dateFormat" if in_sdt_pr => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_sdt_date_fmt = v;
                        }
                    }
                    "w14:checkbox" if in_sdt_pr => {
                        cur_sdt_kind = "checkbox".to_string();
                    }
                    "w14:checked" if in_sdt_pr => {
                        cur_sdt_kind = "checkbox".to_string();
                        if let Some(v) = parse_attr(e, "val") {
                            cur_sdt_checked = v == "1" || v.eq_ignore_ascii_case("true");
                        }
                    }
                    "w:listItem" if in_sdt_dropdown => {
                        if let Some(v) =
                            parse_attr(e, "displayText").or_else(|| parse_attr(e, "value"))
                        {
                            if !v.trim().is_empty() {
                                cur_sdt_items.push(v);
                            }
                        }
                    }
                    "w:tblCellSpacing" if in_tbl_pr && !in_cell => {
                        if let Some(w) = parse_attr(e, "w").and_then(|s| s.parse::<u32>().ok()) {
                            if w > 0 {
                                cur_table.cell_spacing_twips = w;
                            }
                        }
                    }
                    "w:tblpPr" if in_tbl_pr && !in_cell => {
                        cur_table.wrap_around_text = true;
                        if let Some(xs) = parse_attr(e, "tblpXSpec") {
                            if matches!(
                                xs.as_str(),
                                "left" | "center" | "right" | "inside" | "outside"
                            ) {
                                cur_table.float_h_align = xs;
                            }
                        }
                        if let Some(py) = parse_attr(e, "tblpY").and_then(|s| s.parse::<i32>().ok())
                        {
                            cur_table.float_v_offset_twips = py;
                        }
                    }
                    "w:bidiVisual" if in_tbl_pr && !in_cell => {
                        cur_table.bidi_visual = parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "w:tblStyle" if in_tbl_pr && !in_cell => {
                        if let Some(sid) = parse_attr(e, "val") {
                            if let Some(tsm) = table_style_bands.get(&sid) {
                                if cur_table.style_row_band_size == 0 && tsm.row_band >= 1 {
                                    cur_table.style_row_band_size = tsm.row_band;
                                }
                                if cur_table.style_col_band_size == 0 && tsm.col_band >= 1 {
                                    cur_table.style_col_band_size = tsm.col_band;
                                }
                                if cur_table.style_header_fill_hex.is_empty()
                                    && !tsm.header_fill_hex.is_empty()
                                {
                                    cur_table.style_header_fill_hex = tsm.header_fill_hex.clone();
                                }
                                if cur_table.style_band_fill_hex.is_empty()
                                    && !tsm.band_fill_hex.is_empty()
                                {
                                    cur_table.style_band_fill_hex = tsm.band_fill_hex.clone();
                                }
                                if cur_table.style_last_row_fill_hex.is_empty()
                                    && !tsm.last_row_fill_hex.is_empty()
                                {
                                    cur_table.style_last_row_fill_hex =
                                        tsm.last_row_fill_hex.clone();
                                }
                                if tsm.first_col_bold {
                                    cur_table.style_first_col_bold = true;
                                }
                            }
                        }
                    }
                    "w:tblStyleRowBandSize" if in_tbl_pr && !in_cell => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                            if v >= 1 {
                                cur_table.style_row_band_size = v;
                            }
                        }
                    }
                    "w:tblStyleColBandSize" if in_tbl_pr && !in_cell => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                            if v >= 1 {
                                cur_table.style_col_band_size = v;
                            }
                        }
                    }
                    "w:tblInd" if in_tbl_pr && !in_cell => {
                        if let Some(w) = parse_attr(e, "w").and_then(|s| s.parse::<i32>().ok()) {
                            if w != 0 {
                                cur_table.indent_twips = w;
                            }
                        }
                    }
                    "w:jc" if in_tbl_pr && !in_cell => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_table.align = v;
                        }
                    }
                    "w:tblLook" if in_tbl_pr && !in_cell => {
                        if parse_attr(e, "firstRow").as_deref() == Some("1") {
                            cur_table.header_row = true;
                        }
                        if parse_attr(e, "lastRow").as_deref() == Some("1") {
                            cur_table.last_row = true;
                        }
                        if parse_attr(e, "firstColumn").as_deref() == Some("1") {
                            cur_table.first_column = true;
                        }
                        if parse_attr(e, "lastColumn").as_deref() == Some("1") {
                            cur_table.last_column = true;
                        }
                        if parse_attr(e, "noHBand").as_deref() == Some("0") {
                            cur_table.banded_rows = true;
                        }
                        if parse_attr(e, "noVBand").as_deref() == Some("0") {
                            cur_table.banded_columns = true;
                        }
                    }
                    "w:top" if in_tbl_borders && !in_cell => {
                        if let Some(c) = parse_attr(e, "color") {
                            let clean = c.trim().trim_start_matches('#');
                            if !clean.is_empty()
                                && !clean.eq_ignore_ascii_case("auto")
                                && !clean.eq_ignore_ascii_case("999999")
                            {
                                cur_table.border_color = format!("#{clean}");
                            }
                        }
                    }
                    "w:top" if in_tbl_cell_mar && !in_cell => {
                        if let Some(w) = parse_attr(e, "w").and_then(|s| s.parse::<u32>().ok()) {
                            if w > 0 && w != 80 {
                                cur_table.cell_margin_twips = w;
                            }
                        }
                    }
                    "w:trHeight" if in_table && !in_cell => {
                        if cur_table.row_height_twips == 0 {
                            if let Some(v) =
                                parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                            {
                                if v > 0 {
                                    cur_table.row_height_twips = v;
                                }
                            }
                        }
                    }
                    "w:hidden" if in_table && !in_cell => {
                        if parse_attr(e, "val").as_deref() != Some("0") {
                            let ridx = cur_table.rows.len();
                            if !cur_table.hidden_rows.contains(&ridx) {
                                cur_table.hidden_rows.push(ridx);
                            }
                        }
                    }
                    "w:cnfStyle" if in_table && !in_cell => {
                        if let Some(v) = parse_attr(e, "val") {
                            let clean = v.trim();
                            if !clean.is_empty() {
                                let ridx = cur_table.rows.len();
                                if cur_table.row_cnf_styles.len() <= ridx {
                                    cur_table.row_cnf_styles.resize(ridx + 1, String::new());
                                }
                                cur_table.row_cnf_styles[ridx] = clean.to_string();
                            }
                        }
                    }
                    "w:numFmt" if in_sect_footnote_pr => {
                        if doc.footnote_num_fmt.is_empty() {
                            if let Some(v) = parse_attr(e, "val") {
                                if !v.trim().is_empty() {
                                    doc.footnote_num_fmt = v.trim().to_string();
                                }
                            }
                        }
                    }
                    "w:pos" if in_sect_footnote_pr => {
                        if doc.footnote_pos.is_empty() {
                            if let Some(v) = parse_attr(e, "val") {
                                let c = v.trim();
                                if matches!(c, "pageBottom" | "beneathText" | "sectEnd" | "docEnd")
                                {
                                    doc.footnote_pos = c.to_string();
                                }
                            }
                        }
                    }
                    "w:numStart" if in_sect_footnote_pr => {
                        if doc.footnote_num_start == 0 {
                            if let Some(v) =
                                parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                            {
                                if v >= 1 {
                                    doc.footnote_num_start = v;
                                }
                            }
                        }
                    }
                    "w:numRestart" if in_sect_footnote_pr => {
                        if doc.footnote_num_restart.is_empty() {
                            if let Some(v) = parse_attr(e, "val") {
                                let c = v.trim();
                                if matches!(c, "continuous" | "eachSect" | "eachPage") {
                                    doc.footnote_num_restart = c.to_string();
                                }
                            }
                        }
                    }
                    "w:pos" if in_sect_endnote_pr => {
                        if doc.endnote_pos.is_empty() {
                            if let Some(v) = parse_attr(e, "val") {
                                let c = v.trim();
                                if matches!(c, "sectEnd" | "docEnd") {
                                    doc.endnote_pos = c.to_string();
                                }
                            }
                        }
                    }
                    "w:numFmt" if in_sect_endnote_pr => {
                        if doc.endnote_num_fmt.is_empty() {
                            if let Some(v) = parse_attr(e, "val") {
                                let norm = normalize_footnote_num_fmt(&v);
                                if !norm.is_empty() {
                                    doc.endnote_num_fmt = norm.to_string();
                                }
                            }
                        }
                    }
                    "w:numStart" if in_sect_endnote_pr => {
                        if doc.endnote_num_start == 0 {
                            if let Some(v) =
                                parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok())
                            {
                                if v >= 1 {
                                    doc.endnote_num_start = v;
                                }
                            }
                        }
                    }
                    "w:numRestart" if in_sect_endnote_pr => {
                        if doc.endnote_num_restart.is_empty() {
                            if let Some(v) = parse_attr(e, "val") {
                                let c = v.trim();
                                if matches!(c, "continuous" | "eachSect") {
                                    doc.endnote_num_restart = c.to_string();
                                }
                            }
                        }
                    }
                    "w:gridCol" if in_table && !in_cell => {
                        if let Some(w) = parse_attr(e, "w").and_then(|s| s.parse::<u32>().ok()) {
                            if w > 0 {
                                if in_tbl_grid_change {
                                    cur_table.tbl_grid_change_widths_twips.push(w);
                                } else {
                                    cur_table.col_widths_twips.push(w);
                                }
                            }
                        }
                    }
                    "w:jc" if in_cell => {
                        if cur_cell.align.is_empty() {
                            if let Some(v) = parse_attr(e, "val") {
                                cur_cell.align = v;
                            }
                        }
                    }
                    "w:gridSpan" if in_cell => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                            if v > 1 {
                                cur_cell.col_span = v;
                            }
                        }
                    }
                    "w:vMerge" if in_cell => {
                        cur_cell.v_merge = match parse_attr(e, "val").as_deref() {
                            Some("restart") => "restart".to_string(),
                            _ => "continue".to_string(),
                        };
                    }
                    "w:vAlign" if in_cell => {
                        if let Some(v) = parse_attr(e, "val") {
                            let low = v.to_ascii_lowercase();
                            if matches!(low.as_str(), "top" | "center" | "bottom") {
                                cur_cell.v_align = low;
                            }
                        }
                    }
                    "w:vAlign" if !in_cell => {
                        if let Some(v) = parse_attr(e, "val") {
                            let low = v.to_ascii_lowercase();
                            if matches!(low.as_str(), "top" | "center" | "both" | "bottom") {
                                doc.page_setup.vertical_align = low;
                            }
                        }
                    }
                    "w:textDirection" if in_cell => {
                        if let Some(v) = parse_attr(e, "val") {
                            if matches!(v.as_str(), "tbRl" | "btLr" | "lrTb") {
                                cur_cell.text_direction = v;
                            }
                        }
                    }
                    "w:tl2br" if in_cell => {
                        let v = parse_attr(e, "val").unwrap_or_default();
                        if !v.is_empty()
                            && !v.eq_ignore_ascii_case("none")
                            && !v.eq_ignore_ascii_case("nil")
                        {
                            cur_cell.diagonal_border = "tl2br".to_string();
                        }
                    }
                    "w:tr2bl" if in_cell => {
                        let v = parse_attr(e, "val").unwrap_or_default();
                        if !v.is_empty()
                            && !v.eq_ignore_ascii_case("none")
                            && !v.eq_ignore_ascii_case("nil")
                        {
                            cur_cell.diagonal_border = "tr2bl".to_string();
                        }
                    }
                    "w:noWrap" if in_cell => {
                        cur_cell.no_wrap = parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "w:tcFitText" if in_cell => {
                        cur_cell.fit_text = parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "w:hideMark" if in_cell => {
                        cur_cell.hide_mark = parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "w:cnfStyle" if in_cell => {
                        if let Some(v) = parse_attr(e, "val") {
                            if !v.trim().is_empty() {
                                cur_cell.cnf_style = v.trim().to_string();
                            }
                        }
                    }
                    "w:top" if in_tc_mar && in_cell => {
                        if let Some(w) = parse_attr(e, "w").and_then(|s| s.parse::<u32>().ok()) {
                            cur_cell.margin_top_twips = w;
                        }
                    }
                    "w:bottom" if in_tc_mar && in_cell => {
                        if let Some(w) = parse_attr(e, "w").and_then(|s| s.parse::<u32>().ok()) {
                            cur_cell.margin_bottom_twips = w;
                        }
                    }
                    "w:left" if in_tc_mar && in_cell => {
                        if let Some(w) = parse_attr(e, "w").and_then(|s| s.parse::<u32>().ok()) {
                            cur_cell.margin_left_twips = w;
                        }
                    }
                    "w:right" if in_tc_mar && in_cell => {
                        if let Some(w) = parse_attr(e, "w").and_then(|s| s.parse::<u32>().ok()) {
                            cur_cell.margin_right_twips = w;
                        }
                    }
                    "w:tab" if in_tabs => {
                        if let Some(pos) = parse_attr(e, "pos").and_then(|s| s.parse::<u32>().ok())
                        {
                            let align = parse_attr(e, "val").unwrap_or_else(|| "left".to_string());
                            let leader = parse_attr(e, "leader").unwrap_or_default();
                            if align == "right" {
                                cur_p.right_tab_pos_twips = pos;
                                cur_p.right_tab_leader = leader.clone();
                            }
                            cur_p.tab_stops.push(WordTabStop {
                                pos_twips: pos,
                                align,
                                leader,
                            });
                        }
                    }
                    "w:tab" if in_r && in_cell && !in_tabs => cur_cell.text.push('\t'),
                    "w:tab" if in_r && !in_tabs => {
                        cur_run.text.push('\t');
                    }
                    "w:sym" if in_r => {
                        if let Some(f) = parse_attr(e, "font") {
                            cur_run.symbol_font = f;
                        }
                        if let Some(c) = parse_attr(e, "char") {
                            cur_run.symbol_char = c;
                        }
                    }
                    "w:ptab" if in_r => {
                        cur_run.ptab_alignment =
                            parse_attr(e, "alignment").unwrap_or_else(|| "right".to_string());
                        cur_run.ptab_relative_to =
                            parse_attr(e, "relativeTo").unwrap_or_else(|| "margin".to_string());
                        cur_run.ptab_leader =
                            parse_attr(e, "leader").unwrap_or_else(|| "none".to_string());
                    }
                    "w:noBreakHyphen" if in_r => {
                        cur_run.no_break_hyphen = true;
                    }
                    "w:moveFromRangeStart" | "w:moveToRangeStart" => {
                        if let Some(nm) = parse_attr(e, "name") {
                            rev_move_name = nm;
                        }
                    }
                    "w:moveFromRangeEnd" | "w:moveToRangeEnd" => {
                        rev_move_name.clear();
                    }
                    "w:ind" if in_ppr => {
                        if let Some(v) = parse_attr(e, "left").and_then(|s| s.parse::<u32>().ok()) {
                            cur_p.indent_twips = v;
                        }
                        if let Some(rv) = parse_attr(e, "right").and_then(|s| s.parse::<u32>().ok())
                        {
                            cur_p.right_indent_twips = rv;
                        }
                        if let Some(fl) =
                            parse_attr(e, "firstLine").and_then(|s| s.parse::<u32>().ok())
                        {
                            cur_p.first_line_twips = fl;
                        }
                        if let Some(hg) =
                            parse_attr(e, "hanging").and_then(|s| s.parse::<u32>().ok())
                        {
                            cur_p.hanging_twips = hg;
                        }
                    }
                    "w:top" | "w:left" | "w:bottom" | "w:right" | "w:between" | "w:bar"
                        if in_pbdr =>
                    {
                        let val = parse_attr(e, "val").unwrap_or_default();
                        if !val.is_empty()
                            && !val.eq_ignore_ascii_case("none")
                            && !val.eq_ignore_ascii_case("nil")
                        {
                            if tag == "w:bottom" {
                                pbdr_seen_bottom = true;
                            } else {
                                pbdr_seen_other = true;
                            }
                            if tag == "w:between" {
                                cur_p.border_between = true;
                            }
                            if tag == "w:bar" {
                                cur_p.border_bar = true;
                            }
                            let low_val = val.to_ascii_lowercase();
                            let norm_style = match low_val.as_str() {
                                "double" => "double",
                                "dashed" | "dash" => "dashed",
                                "dotted" | "dot" => "dotted",
                                _ => "single",
                            };
                            if cur_p.border_style.is_empty() || norm_style != "single" {
                                cur_p.border_style = norm_style.to_string();
                            }
                            if let Some(c) = parse_attr(e, "color") {
                                if !c.is_empty() && !c.eq_ignore_ascii_case("auto") {
                                    cur_p.border_color = format!("#{}", c.trim_start_matches('#'));
                                } else if cur_p.border_color.is_empty() {
                                    cur_p.border_color = "#185ABD".to_string();
                                }
                            } else if cur_p.border_color.is_empty() {
                                cur_p.border_color = "#185ABD".to_string();
                            }
                        }
                    }
                    "w:bookmarkStart" if in_p => {
                        if cur_p.bookmark.is_empty() {
                            if let Some(nm) = parse_attr(e, "name") {
                                if !nm.is_empty() && !nm.starts_with('_') {
                                    cur_p.bookmark = nm;
                                }
                            }
                        }
                    }
                    "w:permStart" if in_p => {
                        if let Some(grp) = parse_attr(e, "edGrp") {
                            let c = grp.trim();
                            if matches!(
                                c,
                                "everyone" | "editors" | "contributors" | "owners" | "current"
                            ) && cur_p.editable_region_group.is_empty()
                            {
                                cur_p.editable_region_group = c.to_string();
                            }
                        }
                    }
                    "w:rubyAlign" if in_ruby => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_ruby_align = v.trim().to_string();
                        }
                    }
                    "w:hps" if in_ruby => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                            cur_ruby_hps = v;
                        }
                    }
                    "w:spacing" if in_ppr => {
                        if let Some(v) = parse_attr(e, "line").and_then(|s| s.parse::<u32>().ok()) {
                            let rule =
                                parse_attr(e, "lineRule").unwrap_or_else(|| "auto".to_string());
                            if v > 0 && rule == "exact" {
                                cur_p.line_spacing_exact_twips = v;
                            } else if v > 0 && rule == "atLeast" {
                                cur_p.line_spacing_at_least_twips = v;
                            } else if v > 0 {
                                cur_p.line_spacing_pct = ((v * 100) + 120) / 240;
                            }
                        }
                        if let Some(b) = parse_attr(e, "before").and_then(|s| s.parse::<u32>().ok())
                        {
                            cur_p.space_before_twips = b;
                        }
                        if let Some(a) = parse_attr(e, "after").and_then(|s| s.parse::<u32>().ok())
                        {
                            cur_p.space_after_twips = a;
                        }
                        if let Some(ba) = parse_attr(e, "beforeAutospacing") {
                            if ba == "1" || ba.eq_ignore_ascii_case("true") {
                                cur_p.space_before_auto = true;
                            }
                        }
                        if let Some(aa) = parse_attr(e, "afterAutospacing") {
                            if aa == "1" || aa.eq_ignore_ascii_case("true") {
                                cur_p.space_after_auto = true;
                            }
                        }
                    }
                    "w:keepNext" if in_ppr => {
                        cur_p.keep_with_next = parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "w:keepLines" if in_ppr => {
                        cur_p.keep_lines_together = parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "w:widowControl" if in_ppr => {
                        cur_p.widow_control = parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "w:framePr" if in_ppr => {
                        if let Some(dc) = parse_attr(e, "dropCap") {
                            if dc.eq_ignore_ascii_case("drop") || dc.eq_ignore_ascii_case("margin")
                            {
                                let lines = parse_attr(e, "lines")
                                    .and_then(|s| s.parse::<u8>().ok())
                                    .unwrap_or(3)
                                    .clamp(2, 6);
                                cur_p.drop_cap_lines = lines;
                            }
                        }
                    }
                    "w:tblHeader" if in_table => {
                        cur_table.header_row = parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "w:cantSplit" if in_table => {
                        cur_table.cant_split_rows = parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "w:tblCaption" if in_table => {
                        if let Some(v) = parse_attr(e, "val") {
                            if !v.trim().is_empty() {
                                cur_table.caption = v;
                            }
                        }
                    }
                    "w:tblDescription" if in_table => {
                        if let Some(v) = parse_attr(e, "val") {
                            if !v.trim().is_empty() {
                                cur_table.description = v;
                            }
                        }
                    }
                    "w:tblLayout" if in_table => {
                        if parse_attr(e, "type").as_deref() == Some("fixed") {
                            cur_table.layout_fixed = true;
                        }
                    }
                    "w:snapToGrid" if in_ppr && !in_wps_txbx && mc_fallback_depth == 0 => {
                        let v = parse_attr(e, "val").unwrap_or_else(|| "1".to_string());
                        if v == "0" || v.eq_ignore_ascii_case("false") {
                            cur_p.disable_grid_snap = true;
                        }
                    }
                    "wp:extent" if in_wps_anchor && mc_fallback_depth == 0 => {
                        if let Some(cx) = parse_attr(e, "cx").and_then(|s| s.parse::<f64>().ok()) {
                            cur_txbx.w_pt = (cx / 12700.0 * 100.0).round() / 100.0;
                        }
                        if let Some(cy) = parse_attr(e, "cy").and_then(|s| s.parse::<f64>().ok()) {
                            cur_txbx.h_pt = (cy / 12700.0 * 100.0).round() / 100.0;
                        }
                    }
                    "wp:docPr" if in_wps_anchor && mc_fallback_depth == 0 => {
                        if let Some(id) = parse_attr(e, "id").and_then(|s| s.parse::<u32>().ok()) {
                            cur_txbx.id = id;
                        }
                        if let Some(nm) = parse_attr(e, "name") {
                            cur_txbx.name = nm;
                        }
                    }
                    "w:shd" if in_ppr && !in_cell => {
                        if let Some(pat) = parse_attr(e, "val") {
                            let c = pat.trim();
                            if !c.is_empty()
                                && !c.eq_ignore_ascii_case("clear")
                                && !c.eq_ignore_ascii_case("nil")
                                && !c.eq_ignore_ascii_case("solid")
                            {
                                cur_p.shading_pattern = c.to_string();
                            }
                        }
                        if let Some(col) = parse_attr(e, "color") {
                            let clean = col.trim().trim_start_matches('#');
                            if !clean.is_empty() && !clean.eq_ignore_ascii_case("auto") {
                                cur_p.shading_pattern_color = format!("#{clean}");
                            }
                        }
                        if let Some(v) = parse_attr(e, "fill") {
                            let clean = v.trim().trim_start_matches('#');
                            if !clean.is_empty() && !clean.eq_ignore_ascii_case("auto") {
                                cur_p.shading = format!("#{clean}");
                            }
                        }
                    }
                    "w:ilvl" if in_ppr => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u8>().ok()) {
                            cur_p.list_level = v.min(3);
                        }
                    }
                    "w:numId" if in_ppr => {
                        if let Some(v) = parse_attr(e, "val") {
                            if v == "1" {
                                cur_p.list_kind = "bullet".to_string();
                            } else if v != "0" {
                                cur_p.list_kind = "numbered".to_string();
                            }
                        }
                    }
                    "w:numberingChange" if in_ppr => {
                        cur_p.numbering_change_author = parse_attr(e, "author").unwrap_or_default();
                        cur_p.numbering_change_date = parse_attr(e, "date").unwrap_or_default();
                        cur_p.numbering_change_original =
                            parse_attr(e, "original").unwrap_or_default();
                    }
                    "w15:collapsed" if in_ppr => {
                        cur_p.collapsed = parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "w:pageBreakBefore" if in_ppr => cur_p.page_break_before = true,
                    "w:suppressLineNumbers" if in_ppr => {
                        cur_p.suppress_line_numbers = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:contextualSpacing" if in_ppr => {
                        cur_p.contextual_spacing = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:suppressAutoHyphens" if in_ppr => {
                        cur_p.suppress_auto_hyphens = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:mirrorIndents" if in_ppr => {
                        cur_p.mirror_indents = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:bidi" if in_ppr => cur_p.rtl = parse_attr(e, "val").as_deref() != Some("0"),
                    "w:textAlignment" if in_ppr => {
                        if let Some(v) = parse_attr(e, "val") {
                            let clean = v.trim();
                            if matches!(clean, "top" | "center" | "baseline" | "bottom" | "auto") {
                                cur_p.text_alignment = clean.to_string();
                            }
                        }
                    }
                    "w:kinsoku" if in_ppr => {
                        let v = parse_attr(e, "val").unwrap_or_else(|| "1".to_string());
                        if v == "0" || v.eq_ignore_ascii_case("false") {
                            cur_p.disable_kinsoku = true;
                        }
                    }
                    "w:overflowPunct" if in_ppr => {
                        let v = parse_attr(e, "val").unwrap_or_else(|| "1".to_string());
                        if v == "0" || v.eq_ignore_ascii_case("false") {
                            cur_p.disable_overflow_punct = true;
                        }
                    }
                    "w:wordWrap" if in_ppr => {
                        let v = parse_attr(e, "val").unwrap_or_else(|| "1".to_string());
                        if v == "0" || v.eq_ignore_ascii_case("false") {
                            cur_p.disable_word_wrap = true;
                        }
                    }
                    "w:autoSpaceDE" if in_ppr => {
                        let v = parse_attr(e, "val").unwrap_or_else(|| "1".to_string());
                        if v == "0" || v.eq_ignore_ascii_case("false") {
                            cur_p.disable_auto_space_de = true;
                        }
                    }
                    "w:autoSpaceDN" if in_ppr => {
                        let v = parse_attr(e, "val").unwrap_or_else(|| "1".to_string());
                        if v == "0" || v.eq_ignore_ascii_case("false") {
                            cur_p.disable_auto_space_dn = true;
                        }
                    }
                    "w:adjustRightInd" if in_ppr => {
                        let v = parse_attr(e, "val").unwrap_or_else(|| "1".to_string());
                        if v == "0" || v.eq_ignore_ascii_case("false") {
                            cur_p.disable_adjust_right_ind = true;
                        }
                    }
                    "w:topLinePunct" if in_ppr => {
                        cur_p.top_line_punct = parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "w:outlineLvl" if in_ppr => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u8>().ok()) {
                            if v < 9 {
                                cur_p.outline_level = v + 1;
                            }
                        }
                    }
                    "w:rStyle" if in_rpr => {
                        if let Some(v) = parse_attr(e, "val") {
                            if !v.trim().is_empty() {
                                cur_run.char_style_id = v.trim().to_string();
                            }
                        }
                    }
                    "w:b" if in_rpr => cur_run.bold = parse_attr(e, "val").as_deref() != Some("0"),
                    "w:bCs" if in_rpr => {
                        cur_run.bold_cs = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:b" if in_cell => {
                        cur_cell.bold = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:i" if in_rpr => {
                        cur_run.italic = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:iCs" if in_rpr => {
                        cur_run.italic_cs = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:caps" if in_rpr => {
                        cur_run.all_caps = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:smallCaps" if in_rpr => {
                        cur_run.small_caps = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:dstrike" if in_rpr => {
                        cur_run.double_strike = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:shadow" if in_rpr => {
                        cur_run.shadow = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:outline" if in_rpr => {
                        cur_run.outline = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:emboss" if in_rpr => {
                        cur_run.emboss = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:imprint" if in_rpr => {
                        cur_run.imprint = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:w" if in_rpr => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                            if (1..=600).contains(&v) {
                                cur_run.scale_pct = v;
                            }
                        }
                    }
                    "w:position" if in_rpr => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<i32>().ok()) {
                            cur_run.position_half_pt = v;
                        }
                    }
                    "w:kern" if in_rpr => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                            if v > 0 {
                                cur_run.kern_half_pt = v;
                            }
                        }
                    }
                    "w:em" if in_rpr => {
                        if let Some(v) = parse_attr(e, "val") {
                            if !v.eq_ignore_ascii_case("none") && !v.trim().is_empty() {
                                cur_run.emphasis_mark = v.trim().to_string();
                            }
                        }
                    }
                    "w:bdr" if in_rpr => {
                        let st = parse_attr(e, "val").unwrap_or_else(|| "single".to_string());
                        if !st.eq_ignore_ascii_case("none") && !st.eq_ignore_ascii_case("nil") {
                            cur_run.char_border_style = st;
                            if let Some(c) = parse_attr(e, "color") {
                                let clean = c.trim().trim_start_matches('#');
                                if !clean.is_empty() && !clean.eq_ignore_ascii_case("auto") {
                                    cur_run.char_border_color = format!("#{clean}");
                                }
                            }
                            if let Some(sz) =
                                parse_attr(e, "sz").and_then(|s| s.parse::<u32>().ok())
                            {
                                cur_run.char_border_sz = sz;
                            }
                        }
                    }
                    "w:rtl" if in_rpr => cur_run.rtl = parse_attr(e, "val").as_deref() != Some("0"),
                    "w:vanish" if in_rpr => {
                        cur_run.hidden = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:webHidden" if in_rpr => {
                        cur_run.web_hidden = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:noProof" if in_rpr => {
                        cur_run.no_proof = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:specVanish" if in_rpr => {
                        cur_run.spec_vanish = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:effect" if in_rpr => {
                        if let Some(v) = parse_attr(e, "val") {
                            let c = v.trim();
                            if matches!(
                                c,
                                "shimmer"
                                    | "sparkleText"
                                    | "blinkBackground"
                                    | "antsRed"
                                    | "lasVegasLights"
                                    | "marchingBlackAnts"
                            ) {
                                cur_run.text_anim_effect = c.to_string();
                            }
                        }
                    }
                    "w14:ligatures" if in_rpr => {
                        if let Some(v) = parse_attr(e, "val") {
                            if !v.trim().is_empty() {
                                cur_run.ligatures = v.trim().to_string();
                            }
                        }
                    }
                    "w14:numForm" if in_rpr => {
                        if let Some(v) = parse_attr(e, "val") {
                            let c = v.trim();
                            if matches!(c, "default" | "lining" | "oldStyle") {
                                cur_run.num_form = c.to_string();
                            }
                        }
                    }
                    "w14:numSpacing" if in_rpr => {
                        if let Some(v) = parse_attr(e, "val") {
                            let c = v.trim();
                            if matches!(c, "default" | "proportional" | "tabular") {
                                cur_run.num_spacing = c.to_string();
                            }
                        }
                    }
                    "w14:styleSet" if in_rpr => {
                        if let Some(id) = parse_attr(e, "id").and_then(|s| s.parse::<u8>().ok()) {
                            if (1..=20).contains(&id) {
                                cur_run.stylistic_set = id;
                            }
                        }
                    }
                    "w14:shadow" if in_rpr => {
                        cur_run.text_shadow_w14 = true;
                    }
                    "w14:reflection" if in_rpr => {
                        cur_run.reflection = true;
                        if let Some(br) =
                            parse_attr(e, "blurRad").and_then(|s| s.parse::<f64>().ok())
                        {
                            cur_run.reflection_blur_pt = (br / 12700.0 * 100.0).round() / 100.0;
                        }
                        if let Some(dt) = parse_attr(e, "dist").and_then(|s| s.parse::<f64>().ok())
                        {
                            cur_run.reflection_distance_pt = (dt / 12700.0 * 100.0).round() / 100.0;
                        }
                        if let Some(sa) = parse_attr(e, "stA").and_then(|s| s.parse::<f64>().ok()) {
                            cur_run.reflection_alpha_pct =
                                (sa / 1000.0).round().clamp(1.0, 100.0) as u32;
                        }
                    }
                    "w14:cntxtAlts" if in_rpr => {
                        cur_run.contextual_alternates = true;
                    }
                    "w14:lin" if in_rpr && in_w14_text_fill => {
                        if let Some(ang) = parse_attr(e, "ang").and_then(|s| s.parse::<f64>().ok())
                        {
                            cur_run.text_fill_gradient_angle_deg =
                                (ang / 60000.0 * 100.0).round() / 100.0;
                        }
                    }
                    "w14:srgbClr"
                        if in_rpr && (in_w14_glow || in_w14_text_outline || in_w14_text_fill) =>
                    {
                        if let Some(v) = parse_attr(e, "val") {
                            let clean = v.trim().trim_start_matches('#');
                            if !clean.is_empty() {
                                let hex = format!("#{}", clean.to_ascii_uppercase());
                                if in_w14_glow {
                                    cur_run.glow_color = hex;
                                } else if in_w14_text_outline {
                                    cur_run.text_outline_color = hex;
                                } else if in_w14_text_fill {
                                    w14_tf_colors.push(hex);
                                }
                            }
                        }
                    }
                    "w:eastAsianLayout" if in_rpr => {
                        let comb = parse_attr(e, "combine");
                        if comb.as_deref() == Some("1")
                            || comb
                                .as_deref()
                                .map(|s| s.eq_ignore_ascii_case("true"))
                                .unwrap_or(false)
                        {
                            cur_run.east_asian_combine = true;
                            let brk = parse_attr(e, "combineBrackets").unwrap_or_default();
                            cur_run.east_asian_combine_brackets = match brk.trim() {
                                "round" | "square" | "angle" | "curly" => brk.trim().to_string(),
                                _ => "none".to_string(),
                            };
                        }
                        let vert = parse_attr(e, "vert");
                        if vert.as_deref() == Some("1")
                            || vert
                                .as_deref()
                                .map(|s| s.eq_ignore_ascii_case("true"))
                                .unwrap_or(false)
                        {
                            cur_run.east_asian_vert = true;
                        }
                    }
                    "w:fitText" if in_rpr => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                            if v > 0 {
                                cur_run.fit_text_twips = v;
                            }
                        }
                    }
                    "w:lang" if in_rpr => {
                        if let Some(v) = parse_attr(e, "val") {
                            if !v.trim().is_empty() {
                                cur_run.lang = v.trim().to_string();
                            }
                        }
                    }
                    "w:spacing" if in_rpr => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<i32>().ok()) {
                            cur_run.char_spacing_twips = v;
                        }
                    }
                    "w:u" if in_rpr => {
                        let val = parse_attr(e, "val").unwrap_or_else(|| "single".to_string());
                        if val.eq_ignore_ascii_case("none") {
                            cur_run.underline = false;
                            cur_run.underline_style.clear();
                            cur_run.underline_color.clear();
                        } else {
                            cur_run.underline = true;
                            cur_run.underline_style = match val.to_ascii_lowercase().as_str() {
                                "dash" | "dashed" => "dashed".to_string(),
                                "double" => "double".to_string(),
                                "dotted" => "dotted".to_string(),
                                "wave" | "wavy" => "wave".to_string(),
                                _ => "single".to_string(),
                            };
                            if let Some(col) = parse_attr(e, "color") {
                                let clean = col.trim().trim_start_matches('#');
                                if clean.len() == 6 && clean.chars().all(|c| c.is_ascii_hexdigit())
                                {
                                    cur_run.underline_color =
                                        format!("#{}", clean.to_ascii_uppercase());
                                }
                            }
                        }
                    }
                    "w:strike" if in_rpr => {
                        cur_run.strike = parse_attr(e, "val").as_deref() != Some("0")
                    }
                    "w:vertAlign" if in_rpr => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_run.superscript = v == "superscript";
                            cur_run.subscript = v == "subscript";
                        }
                    }
                    "w:color" if in_rpr => {
                        if let Some(v) = parse_attr(e, "val") {
                            if v != "auto" {
                                cur_run.color = format!("#{v}");
                            }
                        }
                    }
                    "w:highlight" if in_rpr => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_run.highlight = v;
                        }
                    }
                    "w:shd" if in_rpr => {
                        if let Some(v) = parse_attr(e, "fill") {
                            let clean = v.trim().trim_start_matches('#');
                            if !clean.is_empty() && !clean.eq_ignore_ascii_case("auto") {
                                cur_run.shading = format!("#{clean}");
                            }
                        }
                    }
                    "w:sz" if in_rpr => {
                        if let Some(v) = parse_attr(e, "val").and_then(|s| s.parse::<f64>().ok()) {
                            cur_run.font_size_pt = v / 2.0;
                        }
                    }
                    "w:rFonts" if in_rpr => {
                        if let Some(v) = parse_attr(e, "ascii").or_else(|| parse_attr(e, "hAnsi")) {
                            cur_run.font_family = v;
                        }
                        if let Some(cs) = parse_attr(e, "cs") {
                            if !cs.trim().is_empty() {
                                cur_run.font_cs = cs;
                            }
                        }
                    }
                    "w:shd" if in_cell && !in_tc_pr_change => {
                        if let Some(v) = parse_attr(e, "fill") {
                            if v != "auto" {
                                cur_cell.shading = format!("#{v}");
                            }
                        }
                    }
                    "wp:extent" if in_r && !in_wps_anchor && mc_fallback_depth == 0 => {
                        let px = |k| {
                            parse_attr(e, k)
                                .and_then(|v| v.parse::<f64>().ok())
                                .map_or(0, |emu| (emu / 9525.0).round() as u32)
                        };
                        cur_run.image_width_px = px("cx");
                        cur_run.image_height_px = px("cy");
                    }
                    "a:blip" if in_r => {
                        if let Some(rid) = parse_attr(e, "embed") {
                            if let Some(fname) = media_rids.get(&rid) {
                                cur_run.image_name = fname.clone();
                            }
                        }
                        // A floating picture has its size on the anchor
                        if in_wps_anchor && cur_run.image_width_px == 0 {
                            cur_run.image_width_px = (cur_txbx.w_pt * 96.0 / 72.0).round() as u32;
                            cur_run.image_height_px = (cur_txbx.h_pt * 96.0 / 72.0).round() as u32;
                        }
                    }
                    "w:pgSz" if !in_sect_pr_change => {
                        if in_p_sect_pr {
                            if let Some(w) = parse_attr(e, "w").and_then(|s| s.parse::<u32>().ok())
                            {
                                cur_p.section_width_twips = w;
                            }
                            if let Some(h) = parse_attr(e, "h").and_then(|s| s.parse::<u32>().ok())
                            {
                                cur_p.section_height_twips = h;
                            }
                            cur_p.section_landscape =
                                parse_attr(e, "orient").as_deref() == Some("landscape");
                        } else {
                            if let Some(w) = parse_attr(e, "w").and_then(|s| s.parse::<u32>().ok())
                            {
                                doc.page_setup.width_twips = w;
                            }
                            if let Some(h) = parse_attr(e, "h").and_then(|s| s.parse::<u32>().ok())
                            {
                                doc.page_setup.height_twips = h;
                            }
                            if parse_attr(e, "orient").as_deref() == Some("landscape") {
                                doc.page_setup.landscape = true;
                            }
                        }
                    }
                    "w:type" if in_sect_pr => {
                        if let Some(v) = parse_attr(e, "val") {
                            let clean = v.trim();
                            if matches!(clean, "nextPage" | "continuous" | "evenPage" | "oddPage") {
                                if in_p_sect_pr {
                                    cur_p.section_break = clean.to_string();
                                } else {
                                    doc.page_setup.section_start_type = clean.to_string();
                                }
                            }
                        }
                    }
                    "w:pgMar" if in_p_sect_pr && !in_sect_pr_change => {
                        cur_p.section_margins_twips = ["top", "right", "bottom", "left"]
                            .iter()
                            .filter_map(|side| parse_attr(e, side)?.parse().ok())
                            .collect();
                    }
                    "w:pgMar" if !in_p_sect_pr && !in_sect_pr_change => {
                        if let Some(v) = parse_attr(e, "top").and_then(|s| s.parse::<u32>().ok()) {
                            doc.page_setup.margin_top_twips = v;
                        }
                        if let Some(v) = parse_attr(e, "bottom").and_then(|s| s.parse::<u32>().ok())
                        {
                            doc.page_setup.margin_bottom_twips = v;
                        }
                        if let Some(v) = parse_attr(e, "left").and_then(|s| s.parse::<u32>().ok()) {
                            doc.page_setup.margin_left_twips = v;
                        }
                        if let Some(v) = parse_attr(e, "right").and_then(|s| s.parse::<u32>().ok())
                        {
                            doc.page_setup.margin_right_twips = v;
                        }
                        if let Some(g) = parse_attr(e, "gutter").and_then(|s| s.parse::<u32>().ok())
                        {
                            doc.page_setup.gutter_twips = g;
                        }
                        if let Some(hd) =
                            parse_attr(e, "header").and_then(|s| s.parse::<u32>().ok())
                        {
                            if hd > 0 {
                                doc.page_setup.header_dist_twips = hd;
                            }
                        }
                        if let Some(fd) =
                            parse_attr(e, "footer").and_then(|s| s.parse::<u32>().ok())
                        {
                            if fd > 0 {
                                doc.page_setup.footer_dist_twips = fd;
                            }
                        }
                    }
                    "w:lnNumType" => {
                        doc.page_setup.line_numbering = true;
                        if let Some(cb) =
                            parse_attr(e, "countBy").and_then(|s| s.parse::<u32>().ok())
                        {
                            if cb > 0 {
                                doc.page_setup.line_num_count_by = cb;
                            }
                        }
                        if let Some(st) = parse_attr(e, "start").and_then(|s| s.parse::<u32>().ok())
                        {
                            doc.page_setup.line_num_start = st.saturating_add(1);
                        }
                        if let Some(dist) =
                            parse_attr(e, "distance").and_then(|s| s.parse::<u32>().ok())
                        {
                            if dist > 0 {
                                doc.page_setup.line_num_distance_twips = dist;
                            }
                        }
                        if let Some(rst) = parse_attr(e, "restart") {
                            doc.page_setup.line_num_restart = rst;
                        }
                    }
                    "w:headerReference" => {
                        if let Some(rid) = parse_attr(e, "id") {
                            if let Some(txt) = header_rids.get(&rid) {
                                match parse_attr(e, "type").as_deref() {
                                    Some("first") => doc.first_header_text = txt.clone(),
                                    Some("even") => doc.even_header_text = txt.clone(),
                                    _ if doc.header_text.is_empty() => {
                                        doc.header_text = txt.clone()
                                    }
                                    _ => {}
                                }
                            }
                        }
                    }
                    "w:footerReference" => {
                        if let Some(rid) = parse_attr(e, "id") {
                            if let Some(txt) = footer_rids.get(&rid) {
                                match parse_attr(e, "type").as_deref() {
                                    Some("first") => doc.first_footer_text = txt.clone(),
                                    Some("even") => doc.even_footer_text = txt.clone(),
                                    _ if doc.footer_text.is_empty() => {
                                        doc.footer_text = txt.clone()
                                    }
                                    _ => {}
                                }
                            }
                        }
                    }
                    "w:pgNumType" => {
                        if let Some(st) = parse_attr(e, "start").and_then(|s| s.parse::<u32>().ok())
                        {
                            doc.page_setup.page_number_start = st;
                        }
                        if let Some(fmt) = parse_attr(e, "fmt") {
                            let norm = normalize_footnote_num_fmt(&fmt);
                            if !norm.is_empty() {
                                doc.page_setup.page_number_fmt = norm.to_string();
                            }
                        }
                        if let Some(cs) =
                            parse_attr(e, "chapStyle").and_then(|s| s.parse::<u8>().ok())
                        {
                            if (1..=9).contains(&cs) {
                                doc.page_setup.page_number_chap_style = cs;
                            }
                        }
                        if let Some(sep) = parse_attr(e, "chapSep") {
                            let c = sep.trim();
                            if matches!(c, "hyphen" | "period" | "colon" | "emDash" | "enDash") {
                                doc.page_setup.page_number_chap_sep = c.to_string();
                            }
                        }
                    }
                    "w:titlePg" => {
                        doc.different_first_page = parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "w:formProt" if in_sect_pr => {
                        doc.page_setup.section_form_prot =
                            parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "w:noEndnote" if in_sect_pr => {
                        doc.page_setup.suppress_endnotes =
                            parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "w:bidi" if in_sect_pr => {
                        doc.page_setup.section_bidi = parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "w:rtlGutter" if in_sect_pr => {
                        doc.page_setup.rtl_gutter = parse_attr(e, "val").as_deref() != Some("0");
                    }
                    "w:docGrid" if in_sect_pr => {
                        if let Some(t) = parse_attr(e, "type") {
                            let clean = t.trim();
                            if matches!(
                                clean,
                                "default" | "lines" | "linesAndChars" | "snapToChars"
                            ) {
                                doc.page_setup.doc_grid_type = clean.to_string();
                            }
                        }
                        if let Some(lp) =
                            parse_attr(e, "linePitch").and_then(|s| s.parse::<u32>().ok())
                        {
                            doc.page_setup.doc_grid_line_pitch = lp;
                        }
                        if let Some(cs) =
                            parse_attr(e, "charSpace").and_then(|s| s.parse::<i32>().ok())
                        {
                            doc.page_setup.doc_grid_char_space = cs;
                        }
                    }
                    "w:paperSrc" if in_sect_pr => {
                        if let Some(f) = parse_attr(e, "first").and_then(|s| s.parse::<u32>().ok())
                        {
                            doc.page_setup.paper_src_first_tray = f;
                        }
                        if let Some(o) = parse_attr(e, "other").and_then(|s| s.parse::<u32>().ok())
                        {
                            doc.page_setup.paper_src_other_tray = o;
                        }
                    }
                    "w:cols" => {
                        if in_p_sect_pr {
                            if let Some(v) =
                                parse_attr(e, "num").and_then(|s| s.parse::<u32>().ok())
                            {
                                cur_p.section_columns = v.max(1);
                            }
                        } else {
                            if let Some(v) =
                                parse_attr(e, "num").and_then(|s| s.parse::<u32>().ok())
                            {
                                doc.page_setup.columns = v.max(1);
                            }
                            if let Some(sep) = parse_attr(e, "sep") {
                                doc.page_setup.column_line_between =
                                    sep == "1" || sep.eq_ignore_ascii_case("true");
                            }
                            if let Some(sp) =
                                parse_attr(e, "space").and_then(|s| s.parse::<u32>().ok())
                            {
                                if sp > 0 && sp != 720 {
                                    doc.page_setup.column_space_twips = sp;
                                }
                            }
                        }
                    }
                    "w:col" if in_cols => {
                        if let Some(w) = parse_attr(e, "w").and_then(|s| s.parse::<u32>().ok()) {
                            if w > 0 {
                                doc.page_setup.column_widths_twips.push(w);
                            }
                        }
                    }
                    "w:top" | "w:left" | "w:bottom" | "w:right" if in_pg_borders => {
                        let val = parse_attr(e, "val").unwrap_or_default();
                        if !val.is_empty()
                            && !val.eq_ignore_ascii_case("none")
                            && !val.eq_ignore_ascii_case("nil")
                        {
                            if !val.eq_ignore_ascii_case("single")
                                && doc.page_setup.page_border_style.is_empty()
                            {
                                doc.page_setup.page_border_style = val.clone();
                            }
                            if let Some(c) = parse_attr(e, "color") {
                                if !c.is_empty() && !c.eq_ignore_ascii_case("auto") {
                                    doc.page_setup.page_border_color =
                                        format!("#{}", c.trim_start_matches('#'));
                                } else if doc.page_setup.page_border_color.is_empty() {
                                    doc.page_setup.page_border_color = "#185ABD".to_string();
                                }
                            } else if doc.page_setup.page_border_color.is_empty() {
                                doc.page_setup.page_border_color = "#185ABD".to_string();
                            }
                            if let Some(sz) =
                                parse_attr(e, "sz").and_then(|s| s.parse::<u32>().ok())
                            {
                                if sz > 0 {
                                    doc.page_setup.page_border_sz = sz;
                                }
                            }
                            if let Some(sp) =
                                parse_attr(e, "space").and_then(|s| s.parse::<u32>().ok())
                            {
                                if sp > 0 && sp != 24 {
                                    match tag.as_str() {
                                        "w:top" => doc.page_setup.page_border_space_top = sp,
                                        "w:bottom" => doc.page_setup.page_border_space_bottom = sp,
                                        "w:left" => doc.page_setup.page_border_space_left = sp,
                                        "w:right" => doc.page_setup.page_border_space_right = sp,
                                        _ => {}
                                    }
                                }
                            }
                            if let Some(sh) = parse_attr(e, "shadow") {
                                if sh == "1" || sh.eq_ignore_ascii_case("true") {
                                    doc.page_setup.page_border_shadow = true;
                                }
                            }
                            if let Some(fr) = parse_attr(e, "frame") {
                                if fr == "1" || fr.eq_ignore_ascii_case("true") {
                                    doc.page_setup.page_border_frame = true;
                                }
                            }
                        }
                    }
                    "w:commentReference" | "w:commentRangeStart" => {
                        if let Some(cid) = parse_attr(e, "id").and_then(|s| s.parse::<u32>().ok()) {
                            comment_block_map.insert(cid, doc.blocks.len());
                        }
                    }
                    "w:footnoteReference" => {
                        if let Some(fid) = parse_attr(e, "id").and_then(|s| s.parse::<u32>().ok()) {
                            footnote_block_map.insert(fid, doc.blocks.len());
                        }
                    }
                    "w:endnoteReference" => {
                        if let Some(eid) = parse_attr(e, "id").and_then(|s| s.parse::<u32>().ok()) {
                            endnote_block_map.insert(eid, doc.blocks.len());
                        }
                    }
                    "w:fldChar" if in_r && in_p => match parse_attr(e, "fldCharType").as_deref() {
                        Some("begin") => {
                            field_phase = 1;
                            active_field_instr.clear();
                            cur_field_ref_target.clear();
                            cur_field_pageref_target.clear();
                            cur_field_doc_kind.clear();
                            cur_field_anchor_hl.clear();
                            cur_ff_type.clear();
                            cur_ff_name.clear();
                            cur_ff_default.clear();
                            cur_ff_checked = false;
                            cur_ff_options.clear();
                            cur_ff_result_idx = None;
                            cur_ff_result_text.clear();
                        }
                        Some("separate") => {
                            let up = active_field_instr.to_ascii_uppercase();
                            if up.contains("TOC") {
                                cur_p.is_toc = true;
                            }
                            if is_index_field_instr(&active_field_instr) {
                                cur_p.is_index = true;
                            }
                            let ck = parse_seq_caption_kind(&active_field_instr);
                            if !ck.is_empty() {
                                cur_p.caption_kind = ck;
                            }
                            if let Some(prt) = parse_pageref_field_target(&active_field_instr) {
                                cur_field_pageref_target = prt;
                            } else if let Some(rt) = parse_ref_field_target(&active_field_instr) {
                                cur_field_ref_target = rt;
                            } else if let Some(dk) = parse_doc_field_kind(&active_field_instr) {
                                cur_field_doc_kind = dk;
                            }
                            if let Some(anc) = parse_hyperlink_field_anchor(&active_field_instr) {
                                cur_field_anchor_hl = format!("#{anc}");
                            }
                            field_phase = 2;
                        }
                        Some("end") => {
                            if !cur_ff_type.is_empty() {
                                let ff_text = match cur_ff_type.as_str() {
                                    "text" => {
                                        if !cur_ff_result_text.is_empty() {
                                            cur_ff_result_text.clone()
                                        } else {
                                            cur_ff_default.clone()
                                        }
                                    }
                                    "dropdown" => {
                                        let idx = cur_ff_result_idx.unwrap_or(0);
                                        cur_ff_options.get(idx).cloned().unwrap_or_default()
                                    }
                                    _ => String::new(),
                                };
                                let ff_def = if cur_ff_type == "dropdown" {
                                    cur_ff_result_idx.map(|i| i.to_string()).unwrap_or_default()
                                } else {
                                    cur_ff_default.clone()
                                };
                                cur_p.runs.push(WordRun {
                                    text: ff_text,
                                    form_field_type: std::mem::take(&mut cur_ff_type),
                                    form_field_name: std::mem::take(&mut cur_ff_name),
                                    form_field_default: ff_def,
                                    form_field_checked: cur_ff_checked,
                                    form_field_options: std::mem::take(&mut cur_ff_options),
                                    ..Default::default()
                                });
                                cur_ff_default.clear();
                                cur_ff_checked = false;
                                cur_ff_result_idx = None;
                                cur_ff_result_text.clear();
                            } else if let Some(xe_entry) = parse_xe_field_entry(&active_field_instr)
                            {
                                if let Some(last_r) = cur_p
                                    .runs
                                    .last_mut()
                                    .filter(|r| r.index_entry_xe.is_empty())
                                {
                                    last_r.index_entry_xe = xe_entry;
                                } else {
                                    cur_p.runs.push(WordRun {
                                        index_entry_xe: xe_entry,
                                        ..Default::default()
                                    });
                                }
                            } else if is_index_field_instr(&active_field_instr) {
                                cur_p.is_index = true;
                            }
                            field_phase = 0;
                            active_field_instr.clear();
                            cur_field_ref_target.clear();
                            cur_field_pageref_target.clear();
                            cur_field_doc_kind.clear();
                            cur_field_anchor_hl.clear();
                        }
                        _ => {}
                    },
                    "w:name" if in_ff_data => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_ff_name = v;
                        }
                    }
                    "w:textInput" if in_ff_data => {
                        cur_ff_type = "text".into();
                    }
                    "w:checkBox" if in_ff_data => {
                        cur_ff_type = "checkbox".into();
                    }
                    "w:ddList" if in_ff_data => {
                        cur_ff_type = "dropdown".into();
                    }
                    "w:default" if in_ff_data => {
                        if in_ff_text {
                            if let Some(v) = parse_attr(e, "val") {
                                cur_ff_default = v;
                            }
                        } else if in_ff_ddlist && cur_ff_result_idx.is_none() {
                            cur_ff_result_idx =
                                parse_attr(e, "val").and_then(|s| s.parse::<usize>().ok());
                        }
                    }
                    "w:checked" if in_ff_data && in_ff_checkbox => {
                        cur_ff_checked = parse_attr(e, "val")
                            .map(|v| v != "0" && !v.eq_ignore_ascii_case("false"))
                            .unwrap_or(true);
                    }
                    "w:result" if in_ff_data && in_ff_ddlist => {
                        cur_ff_result_idx =
                            parse_attr(e, "val").and_then(|s| s.parse::<usize>().ok());
                    }
                    "w:listEntry" if in_ff_data && in_ff_ddlist => {
                        if let Some(v) = parse_attr(e, "val") {
                            cur_ff_options.push(v);
                        }
                    }
                    "w:softHyphen" if in_r => {
                        cur_run.soft_hyphen = true;
                    }
                    "w:br" if in_cell && !in_wps_txbx => cur_cell.text.push('\n'),
                    "w:br" if in_r => match parse_attr(e, "type").as_deref() {
                        Some("page") => cur_p.page_break_before = true,
                        Some("column") => cur_run.break_type = "column".into(),
                        Some("textWrapping")
                            if parse_attr(e, "clear").as_deref() == Some("all") =>
                        {
                            cur_run.break_type = "textWrapping_all".into();
                        }
                        _ => cur_run.text.push('\n'),
                    },
                    _ => {}
                }
            }
            Ok(Event::End(ref e)) => {
                let tag = e.name().as_ref().to_string();
                match tag.as_str() {
                    "w:t" | "w:delText" => in_t = false,
                    "m:t" => in_mt = false,
                    "m:f" if !omath_stack.is_empty() => {
                        if let Some(OmFrame::Frac { num, den, .. }) = omath_stack.pop() {
                            let fmt_part = |p: &str| -> String {
                                let t = p.trim();
                                if t.chars().all(|c| c.is_alphanumeric() || c == '.')
                                    && !t.is_empty()
                                {
                                    t.to_string()
                                } else {
                                    format!("({t})")
                                }
                            };
                            let rendered = format!("{}/{}", fmt_part(&num), fmt_part(&den));
                            if let Some(parent) = omath_stack.last_mut() {
                                parent.push_str(&rendered);
                            }
                        }
                    }
                    "m:sSup" if !omath_stack.is_empty() => {
                        if let Some(OmFrame::Sup { base, sup, .. }) = omath_stack.pop() {
                            let s = sup.trim();
                            let rendered = if s.chars().count() > 1
                                && !s.chars().all(|c| c.is_alphanumeric())
                            {
                                format!("{}^{{{s}}}", base.trim())
                            } else {
                                format!("{}^{s}", base.trim())
                            };
                            if let Some(parent) = omath_stack.last_mut() {
                                parent.push_str(&rendered);
                            }
                        }
                    }
                    "m:sSub" if !omath_stack.is_empty() => {
                        if let Some(OmFrame::Sub { base, sub, .. }) = omath_stack.pop() {
                            let s = sub.trim();
                            let rendered = if s.chars().count() > 1
                                && !s.chars().all(|c| c.is_alphanumeric())
                            {
                                format!("{}_{{{s}}}", base.trim())
                            } else {
                                format!("{}_{s}", base.trim())
                            };
                            if let Some(parent) = omath_stack.last_mut() {
                                parent.push_str(&rendered);
                            }
                        }
                    }
                    "m:rad" if !omath_stack.is_empty() => {
                        if let Some(OmFrame::Rad { body, .. }) = omath_stack.pop() {
                            let rendered = format!("sqrt({})", body.trim());
                            if let Some(parent) = omath_stack.last_mut() {
                                parent.push_str(&rendered);
                            }
                        }
                    }
                    "m:oMath" if !omath_stack.is_empty() => {
                        if let Some(OmFrame::Root(expr)) = omath_stack.pop() {
                            let clean = expr.trim().to_string();
                            if !clean.is_empty() {
                                cur_p.equation_omml = clean;
                            }
                        }
                        omath_stack.clear();
                        in_mt = false;
                    }
                    "w:instrText" => in_doc_instr = false,
                    "w:ffData" => {
                        in_ff_data = false;
                        in_ff_text = false;
                        in_ff_checkbox = false;
                        in_ff_ddlist = false;
                    }
                    "w:textInput" => in_ff_text = false,
                    "w:checkBox" => in_ff_checkbox = false,
                    "w:ddList" => in_ff_ddlist = false,
                    "w:rPrChange" => {
                        in_rpr_change = false;
                        in_rpr = true;
                    }
                    "w:rPr" if !in_rpr_change => {
                        in_rpr = false;
                        in_w14_glow = false;
                        in_w14_text_outline = false;
                        in_w14_text_fill = false;
                    }
                    "w14:glow" => in_w14_glow = false,
                    "w14:textOutline" => in_w14_text_outline = false,
                    "w14:textFill" => {
                        if w14_tf_colors.len() >= 2 {
                            cur_run.text_fill_gradient_start = w14_tf_colors[0].clone();
                            cur_run.text_fill_gradient_end =
                                w14_tf_colors[w14_tf_colors.len() - 1].clone();
                        }
                        w14_tf_colors.clear();
                        in_w14_text_fill = false;
                    }
                    "w:tcMar" => in_tc_mar = false,
                    "mc:Fallback" => {
                        mc_fallback_depth = mc_fallback_depth.saturating_sub(1);
                    }
                    "wp:posOffset" => in_pos_offset = false,
                    "wp:positionH" => in_pos_h = false,
                    "wp:positionV" => in_pos_v = false,
                    "wps:txbx" => in_wps_txbx = false,
                    "wp:anchor" if mc_fallback_depth == 0 => {
                        if cur_txbx_has_wps {
                            doc.text_boxes.push(cur_txbx.clone());
                        }
                        in_wps_anchor = false;
                        cur_txbx_has_wps = false;
                    }
                    "w:rt" => in_ruby_rt = false,
                    "w:rubyBase" => in_ruby_base = false,
                    "w:ruby" => {
                        in_ruby = false;
                        in_ruby_rt = false;
                        in_ruby_base = false;
                        cur_ruby_rt.clear();
                        cur_ruby_align.clear();
                        cur_ruby_hps = 0;
                    }
                    "w:r" if !in_wps_txbx && mc_fallback_depth == 0 => {
                        if in_ruby_rt {
                            // ruby annotation text captured in cur_ruby_rt
                        } else if !cur_ff_type.is_empty() && field_phase == 2 {
                            if !cur_run.text.is_empty() {
                                cur_ff_result_text.push_str(&cur_run.text);
                            }
                        } else if in_p
                            && (!cur_run.text.is_empty()
                                || !cur_run.image_name.is_empty()
                                || !cur_run.symbol_char.is_empty()
                                || !cur_run.ptab_alignment.is_empty()
                                || cur_run.no_break_hyphen
                                || !cur_run.break_type.is_empty()
                                || cur_run.soft_hyphen)
                        {
                            if in_ruby_base && !cur_ruby_rt.is_empty() {
                                cur_run.ruby_text = cur_ruby_rt.clone();
                                cur_run.ruby_align = cur_ruby_align.clone();
                                cur_run.ruby_hps = cur_ruby_hps;
                            }
                            cur_p.runs.push(cur_run.clone());
                        }
                        in_r = false;
                    }
                    "w:pBdr" => {
                        if in_pbdr && pbdr_seen_bottom && !pbdr_seen_other {
                            cur_p.border_bottom_only = true;
                        }
                        in_pbdr = false;
                    }
                    "w:sdtPr" => {
                        in_sdt_pr = false;
                        in_sdt_dropdown = false;
                        in_sdt_placeholder = false;
                    }
                    "w:placeholder" => in_sdt_placeholder = false,
                    "w:dropDownList" | "w:comboBox" => in_sdt_dropdown = false,
                    "w:sdt" => {
                        sdt_depth = sdt_depth.saturating_sub(1);
                        if sdt_depth == 0 {
                            in_sdt = false;
                            in_sdt_pr = false;
                            in_sdt_dropdown = false;
                            in_sdt_placeholder = false;
                            in_repeating_section = false;
                            repeating_block_idx = None;
                        }
                    }
                    "w:tabs" => in_tabs = false,
                    "w:pPrChange" => {
                        in_ppr_change = false;
                        in_ppr = true;
                    }
                    "w:pPr" if !in_ppr_change => {
                        in_ppr = false;
                        in_pbdr = false;
                        in_tabs = false;
                    }
                    "w:pgBorders" => in_pg_borders = false,
                    "w:sectPrChange" => {
                        in_sect_pr_change = false;
                        in_sect_pr = true;
                    }
                    "w:sectPr" if !in_sect_pr_change => {
                        in_sect_pr = false;
                        in_p_sect_pr = false;
                    }
                    "w:footnotePr" => in_sect_footnote_pr = false,
                    "w:endnotePr" => in_sect_endnote_pr = false,
                    "w:hyperlink" => {
                        cur_hyperlink.clear();
                        cur_hyperlink_tooltip.clear();
                    }
                    "w:ins" | "w:del" | "w:moveFrom" | "w:moveTo" => {
                        rev_mode.clear();
                        rev_author.clear();
                        rev_date.clear();
                    }
                    "w:p" if !in_table && in_p && !in_wps_txbx && mc_fallback_depth == 0 => {
                        if in_repeating_section {
                            let item_txt: String =
                                cur_p.runs.iter().map(|r| r.text.as_str()).collect();
                            if let Some(ridx) = repeating_block_idx {
                                if let Some(WordBlock::Paragraph(rep_p)) = doc.blocks.get_mut(ridx)
                                {
                                    rep_p.sdt_repeating_items.push(item_txt);
                                }
                            } else {
                                if !item_txt.is_empty() {
                                    cur_p.sdt_repeating_items.push(item_txt);
                                }
                                repeating_block_idx = Some(doc.blocks.len());
                                doc.blocks.push(WordBlock::Paragraph(cur_p.clone()));
                            }
                        } else {
                            doc.blocks.push(WordBlock::Paragraph(cur_p.clone()));
                        }
                        in_p = false;
                    }
                    "w:tcPrChange" => in_tc_pr_change = false,
                    "w:tc" if in_table => {
                        cur_row.push(cur_cell.clone());
                        in_cell = false;
                        in_tc_mar = false;
                        in_tc_pr_change = false;
                    }
                    "w:tr" if in_table => {
                        cur_table.rows.push(cur_row.clone());
                        in_tr_pr = false;
                        in_tr_pr_change = false;
                    }
                    "w:trPrChange" => {
                        in_tr_pr_change = false;
                        in_tr_pr = true;
                    }
                    "w:trPr" if !in_tr_pr_change => in_tr_pr = false,
                    "w:tblGridChange" => in_tbl_grid_change = false,
                    "w:tblBorders" => in_tbl_borders = false,
                    "w:tblCellMar" => in_tbl_cell_mar = false,
                    "w:tblPrChange" => {
                        in_tbl_pr_change = false;
                        in_tbl_pr = true;
                    }
                    "w:tblPr" if !in_tbl_pr_change => {
                        in_tbl_pr = false;
                        in_tbl_borders = false;
                        in_tbl_cell_mar = false;
                    }
                    "w:tbl" => {
                        // Word asks for row bands in every table, but only some styles have them
                        // (this app also marks bands with a cell colour of its own)
                        let mut cells = cur_table.rows.iter().flatten();
                        let shaded = cells.any(|c| c.shading.eq_ignore_ascii_case("#F1F5F9"));
                        if !shaded
                            && cur_table.style_band_fill_hex.is_empty()
                            && cur_table.style_row_band_size == 0
                        {
                            cur_table.banded_rows = false;
                        }
                        doc.blocks.push(WordBlock::Table(cur_table.clone()));
                        in_table = false;
                        in_tbl_pr = false;
                        in_tbl_borders = false;
                        in_tbl_cell_mar = false;
                    }
                    "w:fldSimple" => cur_fld_simple_kind.clear(),
                    "w:cols" => in_cols = false,
                    _ => {}
                }
            }
            Ok(Event::Text(ref t)) => {
                if mc_fallback_depth > 0 {
                    // skip VML fallback duplicate text
                } else if in_pos_offset && in_wps_anchor {
                    if let Ok(emu) = t.as_ref().trim().parse::<f64>() {
                        let pt = (emu / 12700.0 * 100.0).round() / 100.0;
                        if in_pos_h {
                            cur_txbx.x_pt = pt;
                        } else if in_pos_v {
                            cur_txbx.y_pt = pt;
                        }
                    }
                } else if in_mt && !omath_stack.is_empty() {
                    if let Some(top) = omath_stack.last_mut() {
                        top.push_str(t.as_ref());
                    }
                } else if in_doc_instr && in_p {
                    let s: &str = t.as_ref();
                    active_field_instr.push_str(s);
                    if s.to_ascii_uppercase().contains("TOC") {
                        cur_p.is_toc = true;
                    }
                } else if in_t {
                    let s: &str = t.as_ref();
                    if in_wps_txbx {
                        cur_txbx.text.push_str(s);
                    } else if in_ruby_rt {
                        cur_ruby_rt.push_str(s);
                    } else if in_cell {
                        // The first text sets the format of the whole cell
                        if cur_cell.text.trim().is_empty() && in_r {
                            cur_cell.bold = cur_run.bold;
                            cur_cell.italic = cur_run.italic;
                            cur_cell.font_family = cur_run.font_family.clone();
                            cur_cell.font_size_pt = cur_run.font_size_pt;
                            cur_cell.color = cur_run.color.clone();
                        }
                        cur_cell.text.push_str(s);
                    } else if in_r {
                        cur_run.text.push_str(s);
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    if doc.header_text.is_empty() && !doc.different_first_page {
        if let Some((_, txt)) = header_rids.iter().min_by(|a, b| a.0.cmp(b.0)) {
            doc.header_text = txt.clone();
        }
    }
    if doc.footer_text.is_empty() && !doc.different_first_page {
        if let Some((_, txt)) = footer_rids.iter().min_by(|a, b| a.0.cmp(b.0)) {
            doc.footer_text = txt.clone();
        }
    }
    // Merge Word 16 separate single-char Drop Cap frame paragraphs into the immediately following paragraph
    let mut merged_blocks: Vec<WordBlock> = Vec::with_capacity(doc.blocks.len());
    let mut idx_remap: Vec<usize> = vec![0; doc.blocks.len()];
    let mut bi = 0usize;
    while bi < doc.blocks.len() {
        let mut did_merge = false;
        if bi + 1 < doc.blocks.len() {
            if let (WordBlock::Paragraph(dc_p), WordBlock::Paragraph(next_p)) =
                (&doc.blocks[bi], &doc.blocks[bi + 1])
            {
                let dc_text: String = dc_p.runs.iter().map(|r| r.text.as_str()).collect();
                if dc_p.drop_cap_lines >= 2
                    && dc_text.chars().count() == 1
                    && next_p.drop_cap_lines == 0
                {
                    let mut combined = next_p.clone();
                    combined.drop_cap_lines = dc_p.drop_cap_lines;
                    if let Some(first_run) = combined.runs.first_mut() {
                        first_run.text = format!("{dc_text}{}", first_run.text);
                    } else {
                        combined.runs.push(WordRun {
                            text: dc_text,
                            ..Default::default()
                        });
                    }
                    let new_idx = merged_blocks.len();
                    idx_remap[bi] = new_idx;
                    idx_remap[bi + 1] = new_idx;
                    merged_blocks.push(WordBlock::Paragraph(combined));
                    bi += 2;
                    did_merge = true;
                }
            }
        }
        if !did_merge {
            let new_idx = merged_blocks.len();
            idx_remap[bi] = new_idx;
            merged_blocks.push(doc.blocks[bi].clone());
            bi += 1;
        }
    }
    doc.blocks = merged_blocks;

    for c in &mut doc.comments {
        if let Some(&bidx) = comment_block_map.get(&c.id) {
            c.block_index = idx_remap.get(bidx).copied().unwrap_or(bidx);
        }
    }
    for f in &mut doc.footnotes {
        if let Some(&bidx) = footnote_block_map.get(&f.id) {
            f.block_index = idx_remap.get(bidx).copied().unwrap_or(bidx);
        }
    }
    for en in &mut doc.endnotes {
        if let Some(&bidx) = endnote_block_map.get(&en.id) {
            en.block_index = idx_remap.get(bidx).copied().unwrap_or(bidx);
        }
    }
    Ok(doc)
}

pub fn write_docx_bytes(doc: &WordDocumentModel, is_template: bool) -> Result<Vec<u8>, String> {
    let mut buf = Vec::new();
    {
        let mut zip = ZipWriter::new(Cursor::new(&mut buf));
        let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);

        let main_ct = if is_template {
            "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"
        } else {
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
        };

        let has_watermark = !doc.watermark.trim().is_empty();
        let has_hdr = !doc.header_text.trim().is_empty() || has_watermark;
        let has_ftr = !doc.footer_text.trim().is_empty();
        let has_first_hdr = doc.different_first_page && !doc.first_header_text.trim().is_empty();
        let has_first_ftr = doc.different_first_page && !doc.first_footer_text.trim().is_empty();
        let has_even_hdr = doc.different_odd_even && !doc.even_header_text.trim().is_empty();
        let has_even_ftr = doc.different_odd_even && !doc.even_footer_text.trim().is_empty();
        let has_comments = !doc.comments.is_empty();
        let has_footnotes = !doc.footnotes.is_empty();
        let has_endnotes = !doc.endnotes.is_empty();
        let mut people_authors: Vec<String> = Vec::new();
        let mut push_person = |raw: &str| {
            let a = raw.trim();
            if !a.is_empty() && !people_authors.iter().any(|x| x == a) {
                people_authors.push(a.to_string());
            }
        };
        for c in &doc.comments {
            push_person(if c.author.trim().is_empty() {
                "HMS-EDOC"
            } else {
                c.author.trim()
            });
        }
        if !doc.page_setup.sect_pr_change_author.trim().is_empty() {
            push_person(&doc.page_setup.sect_pr_change_author);
        }
        for b in &doc.blocks {
            match b {
                WordBlock::Paragraph(p) => {
                    push_person(&p.ppr_change_author);
                    push_person(&p.numbering_change_author);
                    for r in &p.runs {
                        push_person(&r.revision_author);
                    }
                }
                WordBlock::Table(t) => {
                    push_person(&t.tbl_pr_change_author);
                    for rr in &t.row_revisions {
                        push_person(&rr.author);
                    }
                    for row in &t.rows {
                        for cell in row {
                            push_person(&cell.tc_pr_change_author);
                        }
                    }
                }
            }
        }
        let has_people = has_comments || !people_authors.is_empty();

        let mut effective_glossary: Vec<WordGlossaryEntry> = doc
            .glossary_entries
            .iter()
            .filter(|g| !g.name.trim().is_empty() || !g.text.trim().is_empty())
            .cloned()
            .collect();
        for (pi, b) in doc.blocks.iter().enumerate() {
            if let WordBlock::Paragraph(p) = b {
                let dp_name = p.sdt_placeholder_doc_part.trim();
                if !dp_name.is_empty()
                    && !effective_glossary.iter().any(|g| g.name.trim() == dp_name)
                {
                    let body_txt: String = p.runs.iter().map(|r| r.text.as_str()).collect();
                    effective_glossary.push(WordGlossaryEntry {
                        name: dp_name.to_string(),
                        category: "General".to_string(),
                        gallery: "placeholder".to_string(),
                        text: if body_txt.is_empty() {
                            "Click or tap here to enter text.".to_string()
                        } else {
                            body_txt
                        },
                        guid: format!("{{2581FC18-8698-4632-9000-F1633415{:04X}}}", 0xE000 + pi),
                    });
                }
            }
        }
        let has_glossary = !effective_glossary.is_empty();
        let bg_hex = doc.page_color.trim().trim_start_matches('#');
        let has_bg = !bg_hex.is_empty() && !bg_hex.eq_ignore_ascii_case("ffffff");

        let mut ct = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>"#,
        );
        ct.push_str(&media_types(
            doc.media.keys(),
            &["rels", "xml", "png", "jpg", "jpeg"],
        ));
        ct.push_str(&format!(
            r#"<Override PartName="/word/document.xml" ContentType="{main_ct}"/>"#
        ));
        ct.push_str(r#"<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>"#);
        ct.push_str(r#"<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>"#);
        ct.push_str(r#"<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>"#);
        ct.push_str(r#"<Override PartName="/word/webSettings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml"/>"#);
        ct.push_str(r#"<Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>"#);
        ct.push_str(r#"<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>"#);
        ct.push_str(r#"<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>"#);
        ct.push_str(r#"<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>"#);
        let has_custom_xml = has_watermark || !doc.custom_props.is_empty();
        if has_custom_xml {
            ct.push_str(r#"<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>"#);
        }
        if has_hdr {
            ct.push_str(r#"<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>"#);
        }
        if has_first_hdr {
            ct.push_str(r#"<Override PartName="/word/header2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>"#);
        }
        if has_even_hdr {
            ct.push_str(r#"<Override PartName="/word/header3.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>"#);
        }
        if has_ftr {
            ct.push_str(r#"<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>"#);
        }
        if has_first_ftr {
            ct.push_str(r#"<Override PartName="/word/footer2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>"#);
        }
        if has_even_ftr {
            ct.push_str(r#"<Override PartName="/word/footer3.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>"#);
        }
        if has_comments {
            ct.push_str(r#"<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/><Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/><Override PartName="/word/commentsIds.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml"/><Override PartName="/word/commentsExtensible.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml"/>"#);
        }
        if has_people {
            ct.push_str(r#"<Override PartName="/word/people.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"/>"#);
        }
        if has_glossary {
            ct.push_str(r#"<Override PartName="/word/glossary/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml"/><Override PartName="/word/glossary/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/glossary/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/><Override PartName="/word/glossary/webSettings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml"/><Override PartName="/word/glossary/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>"#);
        }
        if has_footnotes {
            ct.push_str(r#"<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>"#);
        }
        if has_endnotes {
            ct.push_str(r#"<Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/>"#);
        }
        let valid_custom_xml: Vec<&WordCustomXmlPart> = doc
            .custom_xml_parts
            .iter()
            .filter(|c| !c.xml.trim().is_empty())
            .collect();
        for idx in 1..=valid_custom_xml.len() {
            ct.push_str(&format!(
                r#"<Override PartName="/customXml/itemProps{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>"#
            ));
        }
        ct.push_str("</Types>");
        zip.start_file("[Content_Types].xml", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(ct.as_bytes()).map_err(|e| e.to_string())?;

        let mut root_rels = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>"#,
        );
        if has_custom_xml {
            root_rels.push_str(
                r#"
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>"#,
            );
        }
        root_rels.push_str("\n</Relationships>");
        zip.start_file("_rels/.rels", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(root_rels.as_bytes())
            .map_err(|e| e.to_string())?;

        // Standard Office 16 package metadata (docProps/core.xml, docProps/app.xml, optional custom.xml)
        let para_count = doc
            .blocks
            .iter()
            .filter(|b| matches!(b, WordBlock::Paragraph(_)))
            .count()
            .max(1);
        let word_count: usize = doc
            .blocks
            .iter()
            .map(|b| match b {
                WordBlock::Paragraph(p) => p
                    .runs
                    .iter()
                    .map(|r| r.text.split_whitespace().count())
                    .sum::<usize>(),
                WordBlock::Table(t) => t
                    .rows
                    .iter()
                    .flat_map(|row| row.iter())
                    .map(|c| c.text.split_whitespace().count())
                    .sum::<usize>(),
            })
            .sum();
        let pages_est = para_count.div_ceil(35).max(1);
        let creator = if doc.doc_author.trim().is_empty() {
            "HMS-EDOC"
        } else {
            doc.doc_author.trim()
        };
        let mut core_xml = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">"#,
        );
        if !doc.doc_title.trim().is_empty() {
            core_xml.push_str(&format!(
                "\n  <dc:title>{}</dc:title>",
                xml_escape(doc.doc_title.trim())
            ));
        }
        if !doc.doc_subject.trim().is_empty() {
            core_xml.push_str(&format!(
                "\n  <dc:subject>{}</dc:subject>",
                xml_escape(doc.doc_subject.trim())
            ));
        }
        core_xml.push_str(&format!(
            "\n  <dc:creator>{}</dc:creator>",
            xml_escape(creator)
        ));
        if !doc.doc_keywords.trim().is_empty() {
            core_xml.push_str(&format!(
                "\n  <cp:keywords>{}</cp:keywords>",
                xml_escape(doc.doc_keywords.trim())
            ));
        }
        if !doc.doc_category.trim().is_empty() {
            core_xml.push_str(&format!(
                "\n  <cp:category>{}</cp:category>",
                xml_escape(doc.doc_category.trim())
            ));
        }
        if !doc.doc_description.trim().is_empty() {
            core_xml.push_str(&format!(
                "\n  <dc:description>{}</dc:description>",
                xml_escape(doc.doc_description.trim())
            ));
        }
        if !doc.doc_status.trim().is_empty() {
            core_xml.push_str(&format!(
                "\n  <cp:contentStatus>{}</cp:contentStatus>",
                xml_escape(doc.doc_status.trim())
            ));
        }
        let last_mod_by = if doc.doc_last_modified_by.trim().is_empty() {
            creator
        } else {
            doc.doc_last_modified_by.trim()
        };
        let rev_val = if doc.doc_revision.trim().is_empty() {
            "1"
        } else {
            doc.doc_revision.trim()
        };
        core_xml.push_str(&format!(
            "\n  <cp:lastModifiedBy>{}</cp:lastModifiedBy>\n  <cp:revision>{}</cp:revision>",
            xml_escape(last_mod_by),
            xml_escape(rev_val)
        ));
        if !doc.doc_created_utc.trim().is_empty() {
            core_xml.push_str(&format!(
                "\n  <dcterms:created xsi:type=\"dcterms:W3CDTF\">{}</dcterms:created>",
                xml_escape(doc.doc_created_utc.trim())
            ));
        }
        if !doc.doc_modified_utc.trim().is_empty() {
            core_xml.push_str(&format!(
                "\n  <dcterms:modified xsi:type=\"dcterms:W3CDTF\">{}</dcterms:modified>",
                xml_escape(doc.doc_modified_utc.trim())
            ));
        }
        if !doc.doc_language.trim().is_empty() {
            core_xml.push_str(&format!(
                "\n  <dc:language>{}</dc:language>",
                xml_escape(doc.doc_language.trim())
            ));
        }
        core_xml.push_str("\n</cp:coreProperties>");
        zip.start_file("docProps/core.xml", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(core_xml.as_bytes())
            .map_err(|e| e.to_string())?;

        let char_count: usize = doc
            .blocks
            .iter()
            .map(|b| match b {
                WordBlock::Paragraph(p) => {
                    p.runs.iter().map(|r| r.text.chars().count()).sum::<usize>()
                }
                WordBlock::Table(t) => t
                    .rows
                    .iter()
                    .flat_map(|row| row.iter())
                    .map(|c| c.text.chars().count())
                    .sum::<usize>(),
            })
            .sum();
        let line_est = (char_count.div_ceil(72)).max(para_count);
        let mut app_extra = String::new();
        if !doc.doc_manager.trim().is_empty() {
            app_extra.push_str(&format!(
                "\n  <Manager>{}</Manager>",
                xml_escape(doc.doc_manager.trim())
            ));
        }
        if !doc.doc_company.trim().is_empty() {
            app_extra.push_str(&format!(
                "\n  <Company>{}</Company>",
                xml_escape(doc.doc_company.trim())
            ));
        }
        if !doc.doc_hyperlink_base.trim().is_empty() {
            app_extra.push_str(&format!(
                "\n  <HyperlinkBase>{}</HyperlinkBase>",
                xml_escape(doc.doc_hyperlink_base.trim())
            ));
        }
        let app_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>HMS-EDOC (HMS-ESUITE)</Application>
  <DocSecurity>0</DocSecurity>
  <Pages>{pages_est}</Pages>
  <Words>{word_count}</Words>
  <Characters>{char_count}</Characters>
  <Lines>{line_est}</Lines>
  <Paragraphs>{para_count}</Paragraphs>{app_extra}
  <AppVersion>16.0000</AppVersion>
</Properties>"#
        );
        zip.start_file("docProps/app.xml", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(app_xml.as_bytes())
            .map_err(|e| e.to_string())?;

        if has_custom_xml {
            let mut cxml = String::from(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">"#,
            );
            let mut pid = 2u32;
            if has_watermark {
                cxml.push_str(&format!(
                    "\n  <property fmtid=\"{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}\" pid=\"{pid}\" name=\"HMSWatermark\"><vt:lpwstr>{}</vt:lpwstr></property>",
                    xml_escape(doc.watermark.trim())
                ));
                pid += 1;
            }
            let mut sorted_keys: Vec<&String> = doc.custom_props.keys().collect();
            sorted_keys.sort();
            for k in sorted_keys {
                let k_trim = k.trim();
                if k_trim.is_empty() || k_trim == "HMSWatermark" {
                    continue;
                }
                if let Some(val) = doc.custom_props.get(k) {
                    cxml.push_str(&format!(
                        "\n  <property fmtid=\"{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}\" pid=\"{pid}\" name=\"{}\"><vt:lpwstr>{}</vt:lpwstr></property>",
                        xml_escape(k_trim),
                        xml_escape(val)
                    ));
                    pid += 1;
                }
            }
            cxml.push_str("\n</Properties>");
            zip.start_file("docProps/custom.xml", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(cxml.as_bytes()).map_err(|e| e.to_string())?;
        }

        // Build word/_rels/document.xml.rels + write media + external hyperlinks
        let mut rels_xml = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/webSettings" Target="webSettings.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>"#,
        );
        let mut next_rid = 7u32;
        let hdr_rid = if has_hdr {
            let id = format!("rId{next_rid}");
            next_rid += 1;
            rels_xml.push_str(&format!(
                r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>"#
            ));
            Some(id)
        } else {
            None
        };
        let first_hdr_rid = if has_first_hdr {
            let id = format!("rId{next_rid}");
            next_rid += 1;
            rels_xml.push_str(&format!(
                r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/>"#
            ));
            Some(id)
        } else {
            None
        };
        let even_hdr_rid = if has_even_hdr {
            let id = format!("rId{next_rid}");
            next_rid += 1;
            rels_xml.push_str(&format!(
                r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header3.xml"/>"#
            ));
            Some(id)
        } else {
            None
        };
        let ftr_rid = if has_ftr {
            let id = format!("rId{next_rid}");
            next_rid += 1;
            rels_xml.push_str(&format!(
                r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>"#
            ));
            Some(id)
        } else {
            None
        };
        let first_ftr_rid = if has_first_ftr {
            let id = format!("rId{next_rid}");
            next_rid += 1;
            rels_xml.push_str(&format!(
                r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer2.xml"/>"#
            ));
            Some(id)
        } else {
            None
        };
        let even_ftr_rid = if has_even_ftr {
            let id = format!("rId{next_rid}");
            next_rid += 1;
            rels_xml.push_str(&format!(
                r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer3.xml"/>"#
            ));
            Some(id)
        } else {
            None
        };
        let hf_refs: String = [
            ("header", "default", &hdr_rid),
            ("header", "first", &first_hdr_rid),
            ("header", "even", &even_hdr_rid),
            ("footer", "default", &ftr_rid),
            ("footer", "first", &first_ftr_rid),
            ("footer", "even", &even_ftr_rid),
        ]
        .iter()
        .filter_map(|(part, kind, rid)| {
            let rid = rid.as_ref()?;
            Some(format!(
                r#"<w:{part}Reference w:type="{kind}" r:id="{rid}"/>"#
            ))
        })
        .collect();
        if has_comments {
            let id = format!("rId{next_rid}");
            next_rid += 1;
            rels_xml.push_str(&format!(
                r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>"#
            ));
            let id_ex = format!("rId{next_rid}");
            next_rid += 1;
            rels_xml.push_str(&format!(
                r#"<Relationship Id="{id_ex}" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>"#
            ));
            let id_cid = format!("rId{next_rid}");
            next_rid += 1;
            rels_xml.push_str(&format!(
                r#"<Relationship Id="{id_cid}" Type="http://schemas.microsoft.com/office/2016/09/relationships/commentsIds" Target="commentsIds.xml"/>"#
            ));
            let id_cext = format!("rId{next_rid}");
            next_rid += 1;
            rels_xml.push_str(&format!(
                r#"<Relationship Id="{id_cext}" Type="http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible" Target="commentsExtensible.xml"/>"#
            ));
        }
        if has_people {
            let id_pp = format!("rId{next_rid}");
            next_rid += 1;
            rels_xml.push_str(&format!(
                r#"<Relationship Id="{id_pp}" Type="http://schemas.microsoft.com/office/2011/relationships/people" Target="people.xml"/>"#
            ));
        }
        if has_glossary {
            let id_gl = format!("rId{next_rid}");
            next_rid += 1;
            rels_xml.push_str(&format!(
                r#"<Relationship Id="{id_gl}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/glossaryDocument" Target="glossary/document.xml"/>"#
            ));
        }
        if has_footnotes {
            let id = format!("rId{next_rid}");
            next_rid += 1;
            rels_xml.push_str(&format!(
                r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>"#
            ));
        }
        if has_endnotes {
            let id = format!("rId{next_rid}");
            next_rid += 1;
            rels_xml.push_str(&format!(
                r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/>"#
            ));
        }
        for idx in 1..=valid_custom_xml.len() {
            let id = format!("rId{next_rid}");
            next_rid += 1;
            rels_xml.push_str(&format!(
                r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item{idx}.xml"/>"#
            ));
        }

        let mut img_rids: HashMap<String, String> = HashMap::new();
        for (fname, b64) in &doc.media {
            if let Ok(raw) = B64.decode(b64) {
                let id = format!("rId{next_rid}");
                next_rid += 1;
                let safe_name = Path::new(fname)
                    .file_name()
                    .and_then(|s| s.to_str())
                    .unwrap_or("image.png");
                rels_xml.push_str(&format!(
                    r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/{safe_name}"/>"#
                ));
                img_rids.insert(fname.clone(), id);
                zip.start_file(format!("word/media/{safe_name}"), opts)
                    .map_err(|e| e.to_string())?;
                zip.write_all(&raw).map_err(|e| e.to_string())?;
            }
        }
        let mut hyperlink_rids: HashMap<String, String> = HashMap::new();
        for block in &doc.blocks {
            if let WordBlock::Paragraph(p) = block {
                for run in &p.runs {
                    let url = run.hyperlink.trim();
                    if !url.is_empty() && !url.starts_with('#') && !hyperlink_rids.contains_key(url)
                    {
                        let id = format!("rId{next_rid}");
                        next_rid += 1;
                        rels_xml.push_str(&format!(
                            r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{}" TargetMode="External"/>"#,
                            xml_escape(url)
                        ));
                        hyperlink_rids.insert(url.to_string(), id);
                    }
                }
            }
        }
        rels_xml.push_str("</Relationships>");
        zip.start_file("word/_rels/document.xml.rels", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(rels_xml.as_bytes())
            .map_err(|e| e.to_string())?;

        // styles.xml (include dynamic table styles with <w:tblStylePr> & dynamic character styles)
        let mut custom_styles_xml = String::new();
        let mut seen_tbl_style_ids: Vec<String> = Vec::new();
        let mut seen_char_style_ids: Vec<String> = vec![
            "Strong".to_string(),
            "Emphasis".to_string(),
            "HMSAccentChar".to_string(),
        ];
        let mut seen_para_style_ids: Vec<&str> = Vec::new();
        for blk in &doc.blocks {
            match blk {
                WordBlock::Table(tbl) => {
                    if let Some(sid) = table_style_id_for_table(tbl) {
                        if !seen_tbl_style_ids.contains(&sid) {
                            seen_tbl_style_ids.push(sid.clone());
                            let rb_el = if tbl.style_row_band_size >= 1 {
                                format!(
                                    r#"<w:tblStyleRowBandSize w:val="{}"/>"#,
                                    tbl.style_row_band_size
                                )
                            } else {
                                String::new()
                            };
                            let cb_el = if tbl.style_col_band_size >= 1 {
                                format!(
                                    r#"<w:tblStyleColBandSize w:val="{}"/>"#,
                                    tbl.style_col_band_size
                                )
                            } else {
                                String::new()
                            };
                            let mut cond_prs = String::new();
                            let hdr = tbl.style_header_fill_hex.trim().trim_start_matches('#');
                            if hdr.len() == 6 && hdr.chars().all(|c| c.is_ascii_hexdigit()) {
                                cond_prs.push_str(&format!(
                                    r#"<w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="{}"/></w:tcPr></w:tblStylePr>"#,
                                    hdr.to_ascii_uppercase()
                                ));
                            }
                            let bnd = tbl.style_band_fill_hex.trim().trim_start_matches('#');
                            if bnd.len() == 6 && bnd.chars().all(|c| c.is_ascii_hexdigit()) {
                                cond_prs.push_str(&format!(
                                    r#"<w:tblStylePr w:type="band1Horz"><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="{}"/></w:tcPr></w:tblStylePr>"#,
                                    bnd.to_ascii_uppercase()
                                ));
                            }
                            let lst = tbl.style_last_row_fill_hex.trim().trim_start_matches('#');
                            if lst.len() == 6 && lst.chars().all(|c| c.is_ascii_hexdigit()) {
                                cond_prs.push_str(&format!(
                                    r#"<w:tblStylePr w:type="lastRow"><w:rPr><w:b/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="{}"/></w:tcPr></w:tblStylePr>"#,
                                    lst.to_ascii_uppercase()
                                ));
                            }
                            if tbl.style_first_col_bold {
                                cond_prs.push_str(
                                    r#"<w:tblStylePr w:type="firstCol"><w:rPr><w:b/></w:rPr></w:tblStylePr>"#,
                                );
                            }
                            let tbl_pr_inner = format!("{rb_el}{cb_el}");
                            let tbl_pr_xml = if tbl_pr_inner.is_empty() {
                                String::new()
                            } else {
                                format!("<w:tblPr>{tbl_pr_inner}</w:tblPr>")
                            };
                            custom_styles_xml.push_str(&format!(
                                r#"  <w:style w:type="table" w:styleId="{sid}"><w:name w:val="{sid}"/>{tbl_pr_xml}{cond_prs}</w:style>
"#
                            ));
                        }
                    }
                }
                WordBlock::Paragraph(p) => {
                    let sid = p.style_id.trim();
                    if !sid.is_empty()
                        && !DEFAULT_STYLES_XML.contains(&format!(r#"w:styleId="{sid}""#))
                        && !seen_para_style_ids.contains(&sid)
                    {
                        seen_para_style_ids.push(sid);
                        let builtin = word_styles::builtin_name(sid);
                        let custom = if builtin.is_none() {
                            r#" w:customStyle="1""#
                        } else {
                            ""
                        };
                        let outline = sid
                            .strip_prefix("Heading")
                            .and_then(|n| n.parse::<u8>().ok())
                            .filter(|n| (1..=9).contains(n))
                            .map_or_else(String::new, |n| {
                                format!(r#"<w:pPr><w:outlineLvl w:val="{}"/></w:pPr>"#, n - 1)
                            });
                        custom_styles_xml.push_str(&format!(
                            r#"  <w:style w:type="paragraph"{custom} w:styleId="{}"><w:name w:val="{}"/><w:basedOn w:val="Normal"/>{outline}</w:style>
"#,
                            xml_escape(sid),
                            xml_escape(builtin.as_deref().unwrap_or(sid))
                        ));
                    }
                    for run in &p.runs {
                        let csid = run.char_style_id.trim();
                        if !csid.is_empty() && !seen_char_style_ids.iter().any(|s| s == csid) {
                            seen_char_style_ids.push(csid.to_string());
                            let esc = xml_escape(csid);
                            // The runs of a style read from a file carry its format themselves
                            let props = if csid == "Hyperlink" {
                                r#"<w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr>"#
                            } else if run.font_size_pt > 0.0 {
                                ""
                            } else {
                                r#"<w:rPr><w:b/><w:color w:val="185ABD"/></w:rPr>"#
                            };
                            custom_styles_xml.push_str(&format!(
                                r#"  <w:style w:type="character" w:styleId="{esc}"><w:name w:val="{esc}"/>{props}</w:style>
"#
                            ));
                        }
                    }
                }
            }
        }
        let styles_xml_final = if custom_styles_xml.is_empty() {
            DEFAULT_STYLES_XML.to_string()
        } else {
            DEFAULT_STYLES_XML.replace("</w:styles>", &format!("{custom_styles_xml}</w:styles>"))
        };
        // Text without a format of its own, such as empty paragraphs, looks like most of the text
        let styles_xml_final = match main_font(doc) {
            Some((font, size)) => styles_xml_final.replacen(
                r#"<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/>"#,
                &format!(
                    r#"<w:rFonts w:ascii="{0}" w:hAnsi="{0}"/><w:sz w:val="{size}"/>"#,
                    xml_escape(&font)
                ),
                1,
            ),
            None => styles_xml_final,
        };
        zip.start_file("word/styles.xml", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(styles_xml_final.as_bytes())
            .map_err(|e| e.to_string())?;

        // numbering.xml
        zip.start_file("word/numbering.xml", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(DEFAULT_NUMBERING_XML.as_bytes())
            .map_err(|e| e.to_string())?;

        // settings.xml (Office 16 standard + page background + trackRevisions + mirrorMargins + documentProtection + evenAndOddHeaders + footnotePr + endnotePr)
        let bg_flag = if has_bg {
            "<w:displayBackgroundShape/>"
        } else {
            ""
        };
        let mirror_flag = if doc.mirror_margins {
            "<w:mirrorMargins/>"
        } else {
            ""
        };
        let track_flag = if doc.track_changes {
            "<w:trackRevisions/>"
        } else {
            ""
        };
        let prot_mode = match doc.document_protection_edit.trim() {
            "readOnly" | "comments" | "trackedChanges" | "forms" => {
                doc.document_protection_edit.trim()
            }
            _ if doc.read_only_protection => "readOnly",
            _ => "",
        };
        let prot_flag = if !prot_mode.is_empty() {
            format!(r#"<w:documentProtection w:edit="{prot_mode}" w:enforcement="1"/>"#)
        } else {
            String::new()
        };
        let odd_even_flag = if doc.different_odd_even {
            "<w:evenAndOddHeaders/>"
        } else {
            ""
        };
        let fn_num_fmt_clean = normalize_footnote_num_fmt(&doc.footnote_num_fmt);
        let fn_pos_clean = match doc.footnote_pos.trim() {
            "pageBottom" | "beneathText" | "sectEnd" | "docEnd" => doc.footnote_pos.trim(),
            _ => "",
        };
        let fn_restart_clean = match doc.footnote_num_restart.trim() {
            "continuous" | "eachSect" | "eachPage" => doc.footnote_num_restart.trim(),
            _ => "",
        };
        let mut fn_pr_inner = String::new();
        if !fn_pos_clean.is_empty() {
            fn_pr_inner.push_str(&format!(r#"<w:pos w:val="{fn_pos_clean}"/>"#));
        }
        if !fn_num_fmt_clean.is_empty() {
            fn_pr_inner.push_str(&format!(r#"<w:numFmt w:val="{fn_num_fmt_clean}"/>"#));
        }
        if doc.footnote_num_start >= 2 {
            fn_pr_inner.push_str(&format!(
                r#"<w:numStart w:val="{}"/>"#,
                doc.footnote_num_start.min(16383)
            ));
        }
        if !fn_restart_clean.is_empty() {
            fn_pr_inner.push_str(&format!(r#"<w:numRestart w:val="{fn_restart_clean}"/>"#));
        }
        let footnote_pr_settings = if has_footnotes || !fn_pr_inner.is_empty() {
            let sep_tags = if has_footnotes {
                r#"<w:footnote w:id="-1"/><w:footnote w:id="0"/>"#
            } else {
                ""
            };
            format!("<w:footnotePr>{fn_pr_inner}{sep_tags}</w:footnotePr>")
        } else {
            String::new()
        };

        let en_num_fmt_clean = normalize_footnote_num_fmt(&doc.endnote_num_fmt);
        let en_pos_clean = match doc.endnote_pos.trim() {
            "sectEnd" | "docEnd" => doc.endnote_pos.trim(),
            _ => "",
        };
        let en_restart_clean = match doc.endnote_num_restart.trim() {
            "continuous" | "eachSect" => doc.endnote_num_restart.trim(),
            _ => "",
        };
        let mut en_pr_inner = String::new();
        if !en_pos_clean.is_empty() {
            en_pr_inner.push_str(&format!(r#"<w:pos w:val="{en_pos_clean}"/>"#));
        }
        if !en_num_fmt_clean.is_empty() {
            en_pr_inner.push_str(&format!(r#"<w:numFmt w:val="{en_num_fmt_clean}"/>"#));
        }
        if doc.endnote_num_start >= 2 {
            en_pr_inner.push_str(&format!(
                r#"<w:numStart w:val="{}"/>"#,
                doc.endnote_num_start.min(16383)
            ));
        }
        if !en_restart_clean.is_empty() {
            en_pr_inner.push_str(&format!(r#"<w:numRestart w:val="{en_restart_clean}"/>"#));
        }
        let endnote_pr = if has_endnotes || !en_pr_inner.is_empty() {
            let sep_tags = if has_endnotes {
                r#"<w:endnote w:id="-1"/><w:endnote w:id="0"/>"#
            } else {
                ""
            };
            format!("<w:endnotePr>{en_pr_inner}{sep_tags}</w:endnotePr>")
        } else {
            String::new()
        };
        let default_tab_twips = if doc.default_tab_stop_twips > 0 {
            doc.default_tab_stop_twips.clamp(120, 4320)
        } else {
            720
        };
        let auto_hyph_flag = if doc.auto_hyphenation {
            "<w:autoHyphenation/>"
        } else {
            ""
        };
        let hyph_zone_flag = if doc.hyphenation_zone_twips > 0 {
            format!(
                r#"<w:hyphenationZone w:val="{}"/>"#,
                doc.hyphenation_zone_twips.clamp(60, 2880)
            )
        } else {
            String::new()
        };
        let wp_rec_flag = if doc.read_only_recommended {
            r#"<w:writeProtection w:recommended="1"/>"#
        } else {
            ""
        };
        let gutter_top_flag = if doc.gutter_at_top {
            "<w:gutterAtTop/>"
        } else {
            ""
        };
        let hide_sp_flag = if doc.hide_spelling_errors {
            "<w:hideSpellingErrors/>"
        } else {
            ""
        };
        let hide_gr_flag = if doc.hide_grammar_errors {
            "<w:hideGrammaticalErrors/>"
        } else {
            ""
        };
        let consec_hyph_flag = if doc.consecutive_hyphen_limit > 0 {
            format!(
                r#"<w:consecutiveHyphenLimit w:val="{}"/>"#,
                doc.consecutive_hyphen_limit.min(99)
            )
        } else {
            String::new()
        };
        let no_hyph_caps_flag = if doc.do_not_hyphenate_caps {
            "<w:doNotHyphenateCaps/>"
        } else {
            ""
        };
        let book_fold_flag = if doc.book_fold_printing {
            "<w:bookFoldPrinting/>"
        } else {
            ""
        };
        let book_fold_sheets_flag = if doc.book_fold_sheets > 0 {
            format!(
                r#"<w:bookFoldPrintingSheets w:val="{}"/>"#,
                doc.book_fold_sheets.min(400)
            )
        } else {
            String::new()
        };
        let update_fields_flag = if doc.update_fields_on_open {
            r#"<w:updateFields w:val="true"/>"#
        } else {
            ""
        };
        let view_norm = match doc.view_mode.trim() {
            "print" => "print",
            "web" => "web",
            "outline" => "outline",
            "normal" | "draft" => "normal",
            "masterPages" => "masterPages",
            _ => "",
        };
        let view_flag = if !view_norm.is_empty() {
            format!(r#"<w:view w:val="{view_norm}"/>"#)
        } else {
            String::new()
        };
        let zoom_pct = if doc.zoom_percent > 0 {
            doc.zoom_percent.clamp(10, 500)
        } else {
            100
        };
        let zoom_fit_norm = match doc.zoom_fit.trim() {
            "bestFit" => "bestFit",
            "fullPage" => "fullPage",
            "textFit" => "textFit",
            _ => "",
        };
        let zoom_xml = if !zoom_fit_norm.is_empty() {
            format!(r#"<w:zoom w:val="{zoom_fit_norm}" w:percent="{zoom_pct}"/>"#)
        } else {
            format!(r#"<w:zoom w:percent="{zoom_pct}"/>"#)
        };
        let no_track_moves_flag = if doc.do_not_track_moves {
            "<w:doNotTrackMoves/>"
        } else {
            ""
        };
        let no_track_fmt_flag = if doc.do_not_track_formatting {
            "<w:doNotTrackFormatting/>"
        } else {
            ""
        };
        let no_punct_kern_flag = if doc.no_punctuation_kerning {
            "<w:noPunctuationKerning/>"
        } else {
            ""
        };
        let csc_norm = match doc.char_spacing_control.trim() {
            "doNotCompress" => "doNotCompress",
            "compressPunctuation" => "compressPunctuation",
            "compressPunctuationAndJapaneseKana" => "compressPunctuationAndJapaneseKana",
            _ => "",
        };
        let char_spacing_ctrl_flag = if !csc_norm.is_empty() {
            format!(r#"<w:characterSpacingControl w:val="{csc_norm}"/>"#)
        } else {
            String::new()
        };
        let no_page_bounds_flag = if doc.do_not_display_page_boundaries {
            "<w:doNotDisplayPageBoundaries/>"
        } else {
            ""
        };
        let embed_ttf_flag = if doc.embed_truetype_fonts {
            "<w:embedTrueTypeFonts/>"
        } else {
            ""
        };
        let save_subset_flag = if doc.save_subset_fonts {
            "<w:saveSubsetFonts/>"
        } else {
            ""
        };
        let bdr_no_hdr_flag = if doc.borders_do_not_surround_header {
            "<w:bordersDoNotSurroundHeader/>"
        } else {
            ""
        };
        let bdr_no_ftr_flag = if doc.borders_do_not_surround_footer {
            "<w:bordersDoNotSurroundFooter/>"
        } else {
            ""
        };
        let rev_view_flag = if doc.rev_view_hide_ins_del
            || doc.rev_view_hide_formatting
            || doc.rev_view_hide_comments
        {
            let rv_c = if doc.rev_view_hide_comments { "0" } else { "1" };
            let rv_id = if doc.rev_view_hide_ins_del { "0" } else { "1" };
            let rv_fmt = if doc.rev_view_hide_formatting {
                "0"
            } else {
                "1"
            };
            format!(
                r#"<w:revisionView w:markup="1" w:comments="{rv_c}" w:insDel="{rv_id}" w:formatting="{rv_fmt}"/>"#
            )
        } else {
            String::new()
        };
        let dec_sym_flag = if !doc.decimal_symbol.is_empty() {
            format!(
                r#"<w:decimalSymbol w:val="{}"/>"#,
                xml_escape(&doc.decimal_symbol)
            )
        } else {
            String::new()
        };
        let list_sep_flag = if !doc.list_separator.is_empty() {
            format!(
                r#"<w:listSeparator w:val="{}"/>"#,
                xml_escape(&doc.list_separator)
            )
        } else {
            String::new()
        };
        let remove_pi_flag = if doc.remove_personal_information {
            "<w:removePersonalInformation/>"
        } else {
            ""
        };
        let remove_dt_flag = if doc.remove_date_and_time {
            "<w:removeDateAndTime/>"
        } else {
            ""
        };
        let print_ps_flag = if doc.print_postscript_over_text {
            "<w:printPostScriptOverText/>"
        } else {
            ""
        };
        let print_forms_flag = if doc.print_forms_data {
            "<w:printFormsData/>"
        } else {
            ""
        };
        let no_auto_compress_flag = if doc.do_not_auto_compress_pictures {
            "<w:doNotAutoCompressPictures/>"
        } else {
            ""
        };
        let proof_state_flag = if doc.proof_spelling_clean || doc.proof_grammar_clean {
            let mut attrs = String::new();
            if doc.proof_spelling_clean {
                attrs.push_str(r#" w:spelling="clean""#);
            }
            if doc.proof_grammar_clean {
                attrs.push_str(r#" w:grammar="clean""#);
            }
            format!("<w:proofState{attrs}/>")
        } else {
            String::new()
        };
        let link_styles_flag = if doc.link_styles {
            "<w:linkStyles/>"
        } else {
            ""
        };
        let print_two_on_one_flag = if doc.print_two_on_one {
            "<w:printTwoOnOne/>"
        } else {
            ""
        };
        let mut draw_grid_flags = String::new();
        if doc.drawing_grid_h_twips > 0 {
            draw_grid_flags.push_str(&format!(
                r#"<w:drawingGridHorizontalSpacing w:val="{}"/>"#,
                doc.drawing_grid_h_twips
            ));
        }
        if doc.drawing_grid_v_twips > 0 {
            draw_grid_flags.push_str(&format!(
                r#"<w:drawingGridVerticalSpacing w:val="{}"/>"#,
                doc.drawing_grid_v_twips
            ));
        }
        if doc.display_grid_h_every > 0 {
            draw_grid_flags.push_str(&format!(
                r#"<w:displayHorizontalDrawingGridEvery w:val="{}"/>"#,
                doc.display_grid_h_every
            ));
        }
        if doc.display_grid_v_every > 0 {
            draw_grid_flags.push_str(&format!(
                r#"<w:displayVerticalDrawingGridEvery w:val="{}"/>"#,
                doc.display_grid_v_every
            ));
        }
        if doc.grid_origin_not_margin {
            draw_grid_flags.push_str("<w:doNotUseMarginsForDrawingGridOrigin/>");
        }
        if doc.drawing_grid_h_origin_twips > 0 {
            draw_grid_flags.push_str(&format!(
                r#"<w:drawingGridHorizontalOrigin w:val="{}"/>"#,
                doc.drawing_grid_h_origin_twips
            ));
        }
        if doc.drawing_grid_v_origin_twips > 0 {
            draw_grid_flags.push_str(&format!(
                r#"<w:drawingGridVerticalOrigin w:val="{}"/>"#,
                doc.drawing_grid_v_origin_twips
            ));
        }
        let embed_sys_flag = if doc.embed_system_fonts {
            "<w:embedSystemFonts/>"
        } else {
            ""
        };
        let book_fold_rev_flag = if doc.book_fold_rev_printing {
            "<w:bookFoldRevPrinting/>"
        } else {
            ""
        };
        let no_shade_form_flag = if doc.do_not_shade_form_data {
            "<w:doNotShadeFormData/>"
        } else {
            ""
        };
        let strict_fl_flag = if doc.strict_first_and_last_chars {
            "<w:strictFirstAndLastChars/>"
        } else {
            ""
        };
        let no_lb_after_flag = if !doc.no_line_breaks_after.is_empty() {
            format!(
                r#"<w:noLineBreaksAfter w:lang="ja-JP" w:val="{}"/>"#,
                xml_escape(&doc.no_line_breaks_after)
            )
        } else {
            String::new()
        };
        let no_lb_before_flag = if !doc.no_line_breaks_before.is_empty() {
            format!(
                r#"<w:noLineBreaksBefore w:lang="ja-JP" w:val="{}"/>"#,
                xml_escape(&doc.no_line_breaks_before)
            )
        } else {
            String::new()
        };
        let save_forms_flag = if doc.save_forms_data {
            "<w:saveFormsData/>"
        } else {
            ""
        };
        let style_lock_theme_flag = if doc.style_lock_theme {
            "<w:styleLockTheme/>"
        } else {
            ""
        };
        let style_lock_qf_flag = if doc.style_lock_qf_set {
            "<w:styleLockQFSet/>"
        } else {
            ""
        };
        let no_subdocs_stats_flag = if doc.do_not_include_subdocs_in_stats {
            "<w:doNotIncludeSubdocsInStats/>"
        } else {
            ""
        };
        let forms_design_flag = if doc.forms_design {
            "<w:formsDesign/>"
        } else {
            ""
        };
        let align_bdr_edges_flag = if doc.align_borders_and_edges {
            "<w:alignBordersAndEdges/>"
        } else {
            ""
        };
        let always_placeholder_flag = if doc.always_show_placeholder_text {
            "<w:alwaysShowPlaceholderText/>"
        } else {
            ""
        };
        let click_and_type_flag = if !doc.click_and_type_style.trim().is_empty() {
            format!(
                r#"<w:clickAndTypeStyle w:val="{}"/>"#,
                xml_escape(doc.click_and_type_style.trim())
            )
        } else {
            String::new()
        };
        let default_tbl_style_flag = if !doc.default_table_style.trim().is_empty() {
            format!(
                r#"<w:defaultTableStyle w:val="{}"/>"#,
                xml_escape(doc.default_table_style.trim())
            )
        } else {
            String::new()
        };
        let compat_flag = if (11..=16).contains(&doc.compat_mode) {
            format!(
                r#"<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{}"/></w:compat>"#,
                doc.compat_mode
            )
        } else {
            String::new()
        };
        let doc_type_flag = match doc.document_type.trim() {
            "letter" | "eMail" | "notSpecified" => {
                format!(r#"<w:documentType w:val="{}"/>"#, doc.document_type.trim())
            }
            _ => String::new(),
        };
        let auto_fmt_override_flag = if doc.auto_format_override {
            "<w:autoFormatOverride/>"
        } else {
            ""
        };
        let summary_len_flag = if (1..=100).contains(&doc.summary_length) {
            format!(r#"<w:summaryLength w:val="{}"/>"#, doc.summary_length)
        } else {
            String::new()
        };
        let save_preview_flag = if doc.save_preview_picture {
            "<w:savePreviewPicture/>"
        } else {
            ""
        };
        let no_validate_schema_flag = if doc.do_not_validate_against_schema {
            "<w:doNotValidateAgainstSchema/>"
        } else {
            ""
        };
        let save_xml_only_flag = if doc.save_xml_data_only {
            "<w:saveXmlDataOnly/>"
        } else {
            ""
        };
        let doc_vars_flag = {
            let valid: Vec<&(String, String)> = doc
                .doc_vars
                .iter()
                .filter(|(k, _)| !k.trim().is_empty())
                .collect();
            if valid.is_empty() {
                String::new()
            } else {
                let mut s = String::from("<w:docVars>");
                for (k, v) in valid {
                    s.push_str(&format!(
                        r#"<w:docVar w:name="{}" w:val="{}"/>"#,
                        xml_escape(k.trim()),
                        xml_escape(v)
                    ));
                }
                s.push_str("</w:docVars>");
                s
            }
        };
        let theme_font_lang_flag = {
            let mut attrs = String::new();
            if !doc.theme_font_lang_latin.trim().is_empty() {
                attrs.push_str(&format!(
                    r#" w:val="{}""#,
                    xml_escape(doc.theme_font_lang_latin.trim())
                ));
            }
            if !doc.theme_font_lang_ea.trim().is_empty() {
                attrs.push_str(&format!(
                    r#" w:eastAsia="{}""#,
                    xml_escape(doc.theme_font_lang_ea.trim())
                ));
            }
            if !doc.theme_font_lang_bidi.trim().is_empty() {
                attrs.push_str(&format!(
                    r#" w:bidi="{}""#,
                    xml_escape(doc.theme_font_lang_bidi.trim())
                ));
            }
            if attrs.is_empty() {
                String::new()
            } else {
                format!("<w:themeFontLang{attrs}/>")
            }
        };
        let attached_tpl_trim = doc.attached_template.trim();
        let attached_tpl_flag = if !attached_tpl_trim.is_empty() {
            r#"<w:attachedTemplate r:id="rId1"/>"#
        } else {
            ""
        };
        let mm_doc_type = match doc.mail_merge_doc_type.trim() {
            "formLetters" | "mailingLabels" | "envelopes" | "catalog" => {
                doc.mail_merge_doc_type.trim()
            }
            _ => "",
        };
        let mm_data_type = match doc.mail_merge_data_type.trim() {
            "textFile" | "spreadsheet" | "database" | "native" => doc.mail_merge_data_type.trim(),
            _ => "",
        };
        let mm_query = doc.mail_merge_query.trim();
        let mm_src = doc.mail_merge_data_source.trim();
        let mm_rid = if !attached_tpl_trim.is_empty() {
            "rId2"
        } else {
            "rId1"
        };
        let mail_merge_flag = if !mm_doc_type.is_empty()
            || !mm_data_type.is_empty()
            || !mm_query.is_empty()
            || !mm_src.is_empty()
        {
            let mut inner = String::new();
            let dt = if mm_doc_type.is_empty() {
                "formLetters"
            } else {
                mm_doc_type
            };
            inner.push_str(&format!(r#"<w:mainDocumentType w:val="{dt}"/>"#));
            if !mm_data_type.is_empty() {
                inner.push_str(&format!(r#"<w:dataType w:val="{mm_data_type}"/>"#));
            }
            if !mm_query.is_empty() {
                inner.push_str(&format!(r#"<w:query w:val="{}"/>"#, xml_escape(mm_query)));
            }
            if !mm_src.is_empty() {
                inner.push_str(&format!(r#"<w:dataSource r:id="{mm_rid}"/>"#));
            }
            format!("<w:mailMerge>{inner}</w:mailMerge>")
        } else {
            String::new()
        };
        let active_ws_flag = if !doc.active_writing_style_lang.trim().is_empty() {
            format!(
                r#"<w:activeWritingStyle w:lang="{}" w:vendorID="64" w:dllVersion="131078" w:nlCheck="1" w:checkStyle="1" w:appName="MSWord"/>"#,
                xml_escape(doc.active_writing_style_lang.trim())
            )
        } else {
            String::new()
        };
        let rsids_flag = {
            let mut clean_rsids: Vec<String> = doc
                .rsids
                .iter()
                .map(|s| s.trim().to_ascii_uppercase())
                .filter(|s| s.len() == 8 && s.chars().all(|c| c.is_ascii_hexdigit()))
                .collect();
            let root_clean = doc.rsid_root.trim().to_ascii_uppercase();
            let root = if root_clean.len() == 8 && root_clean.chars().all(|c| c.is_ascii_hexdigit())
            {
                if !clean_rsids.contains(&root_clean) {
                    clean_rsids.insert(0, root_clean.clone());
                }
                root_clean
            } else if let Some(first) = clean_rsids.first() {
                first.clone()
            } else {
                String::new()
            };
            if root.is_empty() {
                String::new()
            } else {
                let mut s = format!(r#"<w:rsids><w:rsidRoot w:val="{root}"/>"#);
                for rsid in &clean_rsids {
                    s.push_str(&format!(r#"<w:rsid w:val="{rsid}"/>"#));
                }
                s.push_str("</w:rsids>");
                s
            }
        };
        let settings_ns_r = if !attached_tpl_trim.is_empty() || !mm_src.is_empty() {
            r#" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#
        } else {
            ""
        };
        let settings_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"{settings_ns_r}>{wp_rec_flag}{view_flag}{zoom_xml}{remove_pi_flag}{remove_dt_flag}{no_page_bounds_flag}{bg_flag}{proof_state_flag}{attached_tpl_flag}{link_styles_flag}{doc_type_flag}{mail_merge_flag}{print_ps_flag}{print_forms_flag}{save_forms_flag}{embed_ttf_flag}{embed_sys_flag}{save_subset_flag}{mirror_flag}{bdr_no_hdr_flag}{bdr_no_ftr_flag}{align_bdr_edges_flag}{gutter_top_flag}{hide_sp_flag}{hide_gr_flag}{active_ws_flag}{rev_view_flag}{track_flag}{no_track_moves_flag}{no_track_fmt_flag}{prot_flag}{auto_fmt_override_flag}<w:defaultTabStop w:val="{default_tab_twips}"/>{draw_grid_flags}{no_shade_form_flag}{auto_hyph_flag}{hyph_zone_flag}{consec_hyph_flag}{no_hyph_caps_flag}{book_fold_rev_flag}{book_fold_flag}{book_fold_sheets_flag}{odd_even_flag}{no_punct_kern_flag}{char_spacing_ctrl_flag}{strict_fl_flag}{no_lb_after_flag}{no_lb_before_flag}{print_two_on_one_flag}{summary_len_flag}{save_preview_flag}{no_validate_schema_flag}{save_xml_only_flag}{footnote_pr_settings}{endnote_pr}{no_auto_compress_flag}{update_fields_flag}{forms_design_flag}{always_placeholder_flag}{click_and_type_flag}{default_tbl_style_flag}{style_lock_theme_flag}{style_lock_qf_flag}{no_subdocs_stats_flag}{compat_flag}{doc_vars_flag}{rsids_flag}{theme_font_lang_flag}{dec_sym_flag}{list_sep_flag}</w:settings>"#
        );
        zip.start_file("word/settings.xml", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(settings_xml.as_bytes())
            .map_err(|e| e.to_string())?;
        if !attached_tpl_trim.is_empty() || !mm_src.is_empty() {
            let mut srels_inner = String::new();
            if !attached_tpl_trim.is_empty() {
                srels_inner.push_str(&format!(
                    r#"<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate" Target="{}" TargetMode="External"/>"#,
                    xml_escape(attached_tpl_trim)
                ));
            }
            if !mm_src.is_empty() {
                srels_inner.push_str(&format!(
                    r#"<Relationship Id="{mm_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/mailMergeSource" Target="{}" TargetMode="External"/>"#,
                    xml_escape(mm_src)
                ));
            }
            let srels_xml = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{srels_inner}</Relationships>"#
            );
            zip.start_file("word/_rels/settings.xml.rels", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(srels_xml.as_bytes())
                .map_err(|e| e.to_string())?;
        }

        // Word 16 Custom XML Data Store parts (customXml/item{N}.xml + itemProps{N}.xml + _rels/item{N}.xml.rels)
        for (ci, cxp) in valid_custom_xml.iter().enumerate() {
            let idx = ci + 1;
            let guid = if !cxp.item_id.trim().is_empty() {
                cxp.item_id.trim().to_string()
            } else {
                format!("{{7111E11F-BCD3-40EE-9CED-F00F3E1E{:04X}}}", 0x1400 + idx)
            };
            let schema_refs = if !cxp.schema_uri.trim().is_empty() {
                format!(
                    r#"<ds:schemaRefs><ds:schemaRef ds:uri="{}"/></ds:schemaRefs>"#,
                    xml_escape(cxp.schema_uri.trim())
                )
            } else {
                "<ds:schemaRefs/>".to_string()
            };
            let props_xml = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="no"?>
<ds:datastoreItem ds:itemID="{}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml">{schema_refs}</ds:datastoreItem>"#,
                xml_escape(&guid)
            );
            let item_rels_xml = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps{idx}.xml"/></Relationships>"#
            );
            zip.start_file(format!("customXml/item{idx}.xml"), opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(cxp.xml.as_bytes())
                .map_err(|e| e.to_string())?;
            zip.start_file(format!("customXml/itemProps{idx}.xml"), opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(props_xml.as_bytes())
                .map_err(|e| e.to_string())?;
            zip.start_file(format!("customXml/_rels/item{idx}.xml.rels"), opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(item_rels_xml.as_bytes())
                .map_err(|e| e.to_string())?;
        }

        if has_glossary {
            let mut gl_xml = String::from(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:glossaryDocument xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w14 w15"><w:docParts>"#,
            );
            for (gi, ge) in effective_glossary.iter().enumerate() {
                let g_name = if ge.name.trim().is_empty() {
                    format!("BuildingBlock_{}", gi + 1)
                } else {
                    ge.name.trim().to_string()
                };
                let g_cat = if ge.category.trim().is_empty() {
                    "General"
                } else {
                    ge.category.trim()
                };
                let g_gal = match ge.gallery.trim() {
                    "placeholder" | "autoTxt" | "custom1" | "headers" | "footers" | "coverPg"
                    | "tbls" | "txtBox" | "watermarks" => ge.gallery.trim(),
                    _ => "placeholder",
                };
                let g_type = if g_gal == "placeholder" {
                    "bbPlcHdr"
                } else {
                    "autoTxt"
                };
                let g_guid = if ge.guid.trim().is_empty() {
                    format!("{{2581FC18-8698-4632-9000-F1633415{:04X}}}", 0xA000 + gi)
                } else {
                    ge.guid.trim().to_string()
                };
                gl_xml.push_str(&format!(
                    r#"<w:docPart><w:docPartPr><w:name w:val="{}"/><w:category><w:name w:val="{}"/><w:gallery w:val="{g_gal}"/></w:category><w:types><w:type w:val="{g_type}"/></w:types><w:behaviors><w:behavior w:val="content"/></w:behaviors><w:guid w:val="{}"/></w:docPartPr><w:docPartBody><w:p><w:r><w:t xml:space="preserve">{}</w:t></w:r></w:p></w:docPartBody></w:docPart>"#,
                    xml_escape(&g_name),
                    xml_escape(g_cat),
                    xml_escape(&g_guid),
                    xml_escape(&ge.text)
                ));
            }
            gl_xml.push_str("</w:docParts></w:glossaryDocument>");
            let gl_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/webSettings" Target="webSettings.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/></Relationships>"#;
            let gl_styles = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="character" w:styleId="PlaceholderText"><w:name w:val="Placeholder Text"/><w:rPr><w:color w:val="808080"/></w:rPr></w:style></w:styles>"#;
            let gl_settings = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:defaultTabStop w:val="720"/></w:settings>"#;
            zip.start_file("word/glossary/document.xml", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(gl_xml.as_bytes())
                .map_err(|e| e.to_string())?;
            zip.start_file("word/glossary/_rels/document.xml.rels", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(gl_rels.as_bytes())
                .map_err(|e| e.to_string())?;
            zip.start_file("word/glossary/styles.xml", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(gl_styles.as_bytes())
                .map_err(|e| e.to_string())?;
            zip.start_file("word/glossary/settings.xml", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(gl_settings.as_bytes())
                .map_err(|e| e.to_string())?;
            zip.start_file("word/glossary/webSettings.xml", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(DEFAULT_WEB_SETTINGS_XML.as_bytes())
                .map_err(|e| e.to_string())?;
            zip.start_file("word/glossary/fontTable.xml", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(DEFAULT_FONT_TABLE_XML.as_bytes())
                .map_err(|e| e.to_string())?;
        }

        // fontTable.xml, webSettings.xml, theme/theme1.xml (Office 16 package parity parts flagged by REA compare_artifacts)
        zip.start_file("word/fontTable.xml", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(DEFAULT_FONT_TABLE_XML.as_bytes())
            .map_err(|e| e.to_string())?;
        zip.start_file("word/webSettings.xml", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(DEFAULT_WEB_SETTINGS_XML.as_bytes())
            .map_err(|e| e.to_string())?;
        zip.start_file("word/theme/theme1.xml", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(DEFAULT_WORD_THEME_XML.as_bytes())
            .map_err(|e| e.to_string())?;

        if has_hdr {
            zip.start_file("word/header1.xml", opts)
                .map_err(|e| e.to_string())?;
            let wm_vml = if has_watermark {
                build_watermark_vml_xml(doc.watermark.trim())
            } else {
                String::new()
            };
            let hdr_p = if !doc.header_text.trim().is_empty() {
                format!("<w:p>{}</w:p>", build_hf_runs_xml(&doc.header_text))
            } else {
                String::new()
            };
            let hxml = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">{hdr_p}{wm_vml}</w:hdr>"#
            );
            zip.write_all(hxml.as_bytes()).map_err(|e| e.to_string())?;
        }
        if has_first_hdr {
            zip.start_file("word/header2.xml", opts)
                .map_err(|e| e.to_string())?;
            let hxml = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p>{}</w:p></w:hdr>"#,
                build_hf_runs_xml(&doc.first_header_text)
            );
            zip.write_all(hxml.as_bytes()).map_err(|e| e.to_string())?;
        }
        if has_even_hdr {
            zip.start_file("word/header3.xml", opts)
                .map_err(|e| e.to_string())?;
            let hxml = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p>{}</w:p></w:hdr>"#,
                build_hf_runs_xml(&doc.even_header_text)
            );
            zip.write_all(hxml.as_bytes()).map_err(|e| e.to_string())?;
        }
        if has_ftr {
            zip.start_file("word/footer1.xml", opts)
                .map_err(|e| e.to_string())?;
            let fxml = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p>{}</w:p></w:ftr>"#,
                build_hf_runs_xml(&doc.footer_text)
            );
            zip.write_all(fxml.as_bytes()).map_err(|e| e.to_string())?;
        }
        if has_first_ftr {
            zip.start_file("word/footer2.xml", opts)
                .map_err(|e| e.to_string())?;
            let fxml = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p>{}</w:p></w:ftr>"#,
                build_hf_runs_xml(&doc.first_footer_text)
            );
            zip.write_all(fxml.as_bytes()).map_err(|e| e.to_string())?;
        }
        if has_even_ftr {
            zip.start_file("word/footer3.xml", opts)
                .map_err(|e| e.to_string())?;
            let fxml = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p>{}</w:p></w:ftr>"#,
                build_hf_runs_xml(&doc.even_footer_text)
            );
            zip.write_all(fxml.as_bytes()).map_err(|e| e.to_string())?;
        }
        if has_footnotes {
            let mut fnxml = String::from(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>
  <w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>"#,
            );
            for f in &doc.footnotes {
                let fid = f.id.max(1);
                fnxml.push_str(&format!(
                    r#"<w:footnote w:id="{fid}"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> {}</w:t></w:r></w:p></w:footnote>"#,
                    xml_escape(&f.text)
                ));
            }
            fnxml.push_str("</w:footnotes>");
            zip.start_file("word/footnotes.xml", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(fnxml.as_bytes()).map_err(|e| e.to_string())?;
        }
        if has_endnotes {
            let mut enxml = String::from(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>
  <w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>"#,
            );
            for en in &doc.endnotes {
                let eid = en.id.max(1);
                enxml.push_str(&format!(
                    r#"<w:endnote w:id="{eid}"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:endnoteRef/></w:r><w:r><w:t xml:space="preserve"> {}</w:t></w:r></w:p></w:endnote>"#,
                    xml_escape(&en.text)
                ));
            }
            enxml.push_str("</w:endnotes>");
            zip.start_file("word/endnotes.xml", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(enxml.as_bytes()).map_err(|e| e.to_string())?;
        }
        if has_comments {
            let mut cxml = String::from(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">"#,
            );
            let mut cex_xml = String::from(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">"#,
            );
            let mut cids_xml = String::from(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w16cid:commentsIds xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid">"#,
            );
            let mut cext_xml = String::from(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex">"#,
            );
            for c in &doc.comments {
                let pid = if c.para_id.trim().is_empty() {
                    format!("55F9{:04X}", c.id + 1)
                } else {
                    c.para_id.trim().to_string()
                };
                let did = if c.durable_id.trim().is_empty() {
                    format!("7A1C{:04X}", c.id + 1)
                } else {
                    c.durable_id.trim().to_string()
                };
                let auth = if c.author.trim().is_empty() {
                    "HMS-EDOC"
                } else {
                    c.author.trim()
                };
                cxml.push_str(&format!(
                    r#"<w:comment w:id="{}" w:author="{}" w:date="{}"><w:p w14:paraId="{}"><w:r><w:t xml:space="preserve">{}</w:t></w:r></w:p></w:comment>"#,
                    c.id,
                    xml_escape(auth),
                    xml_escape(&c.date),
                    xml_escape(&pid),
                    xml_escape(&c.text)
                ));
                let parent_attr = if !c.parent_para_id.trim().is_empty() {
                    format!(
                        r#" w15:paraIdParent="{}""#,
                        xml_escape(c.parent_para_id.trim())
                    )
                } else {
                    String::new()
                };
                let done_bit = if c.done { "1" } else { "0" };
                cex_xml.push_str(&format!(
                    r#"<w15:commentEx w15:paraId="{}"{parent_attr} w15:done="{done_bit}"/>"#,
                    xml_escape(&pid)
                ));
                cids_xml.push_str(&format!(
                    r#"<w16cid:commentId w16cid:paraId="{}" w16cid:durableId="{}"/>"#,
                    xml_escape(&pid),
                    xml_escape(&did)
                ));
                let date_utc = if c.date.trim().is_empty() {
                    "2026-12-05T00:00:00Z"
                } else {
                    c.date.trim()
                };
                cext_xml.push_str(&format!(
                    r#"<w16cex:commentExtensible w16cex:durableId="{}" w16cex:dateUtc="{}"/>"#,
                    xml_escape(&did),
                    xml_escape(date_utc)
                ));
            }
            cxml.push_str("</w:comments>");
            cex_xml.push_str("</w15:commentsEx>");
            cids_xml.push_str("</w16cid:commentsIds>");
            cext_xml.push_str("</w16cex:commentsExtensible>");
            zip.start_file("word/comments.xml", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(cxml.as_bytes()).map_err(|e| e.to_string())?;
            zip.start_file("word/commentsExtended.xml", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(cex_xml.as_bytes())
                .map_err(|e| e.to_string())?;
            zip.start_file("word/commentsIds.xml", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(cids_xml.as_bytes())
                .map_err(|e| e.to_string())?;
            zip.start_file("word/commentsExtensible.xml", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(cext_xml.as_bytes())
                .map_err(|e| e.to_string())?;
        }
        if has_people {
            let mut ppl_xml = String::from(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">"#,
            );
            for (idx, auth) in people_authors.iter().enumerate() {
                ppl_xml.push_str(&format!(
                    r#"<w15:person w15:author="{}"><w15:presenceInfo w15:providerId="None" w15:userId="hms_user_{}"/></w15:person>"#,
                    xml_escape(auth),
                    idx + 1
                ));
            }
            ppl_xml.push_str("</w15:people>");
            zip.start_file("word/people.xml", opts)
                .map_err(|e| e.to_string())?;
            zip.write_all(ppl_xml.as_bytes())
                .map_err(|e| e.to_string())?;
        }

        // word/document.xml
        let mut body = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" mc:Ignorable="w14 w15">"#,
        );
        if has_bg {
            body.push_str(&format!(
                r#"<w:background w:color="{}"/>"#,
                xml_escape(bg_hex)
            ));
        }
        body.push_str("<w:body>");
        let mut img_id_seq = 1u32;
        let mut rev_id_seq = 1u32;
        let mut bm_id_seq = 0u32;
        let mut fit_text_id_seq = 1001u32;
        let mut caption_seqs: HashMap<String, u32> = HashMap::new();
        for (bidx, block) in doc.blocks.iter().enumerate() {
            match block {
                WordBlock::Paragraph(p) => {
                    // Word 16 Drop Cap: split leading character into a dedicated <w:framePr w:dropCap="drop" w:lines="N"/> paragraph
                    let mut p_work_runs = p.runs.clone();
                    let mut inline_drop_cap = 0u8;
                    if p.drop_cap_lines >= 2 {
                        let lines = p.drop_cap_lines.clamp(2, 6);
                        let mut extracted: Option<(char, WordRun)> = None;
                        for r in &mut p_work_runs {
                            if let Some(first_ch) = r.text.chars().next() {
                                let rest = r.text[first_ch.len_utf8()..].to_string();
                                let mut dc_run = r.clone();
                                dc_run.text = first_ch.to_string();
                                r.text = rest;
                                extracted = Some((first_ch, dc_run));
                                break;
                            }
                        }
                        if let Some((first_ch, dc_run)) = extracted {
                            let has_remaining = p_work_runs.iter().any(|r| !r.text.is_empty());
                            if has_remaining {
                                let ff = if dc_run.font_family.is_empty() {
                                    "Calibri"
                                } else {
                                    dc_run.font_family.as_str()
                                };
                                let dc_sz = ((if dc_run.font_size_pt > 0.0 {
                                    dc_run.font_size_pt
                                } else {
                                    11.0
                                }) * (lines as f64)
                                    * 1.9
                                    * 2.0)
                                    .round() as u32;
                                let color_xml = if !dc_run.color.is_empty() {
                                    format!(
                                        r#"<w:color w:val="{}"/>"#,
                                        xml_escape(dc_run.color.trim_start_matches('#'))
                                    )
                                } else {
                                    String::new()
                                };
                                body.push_str(&format!(
                                    r#"<w:p><w:pPr><w:keepNext/><w:framePr w:dropCap="drop" w:lines="{lines}" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="{}" w:hAnsi="{}"/>{color_xml}<w:sz w:val="{dc_sz}"/><w:szCs w:val="{dc_sz}"/></w:rPr><w:t>{}</w:t></w:r></w:p>"#,
                                    xml_escape(ff),
                                    xml_escape(ff),
                                    xml_escape(&first_ch.to_string())
                                ));
                            } else {
                                p_work_runs = p.runs.clone();
                                inline_drop_cap = lines;
                            }
                        }
                    }
                    let sdt_kind_norm = p.sdt_kind.trim().to_ascii_lowercase();
                    let is_repeating_section = sdt_kind_norm == "repeating_section"
                        || !p.sdt_repeating_section_title.trim().is_empty()
                        || !p.sdt_repeating_items.is_empty();
                    let wrap_sdt = matches!(
                        sdt_kind_norm.as_str(),
                        "text"
                            | "richtext"
                            | "dropdown"
                            | "combobox"
                            | "date"
                            | "checkbox"
                            | "repeating_section"
                            | "picture"
                            | "citation"
                            | "bibliography"
                    ) || is_repeating_section
                        || !p.sdt_binding_xpath.trim().is_empty()
                        || !p.sdt_lock.trim().is_empty()
                        || !p.sdt_placeholder_doc_part.trim().is_empty()
                        || p.sdt_showing_placeholder
                        || !p.sdt_color.trim().is_empty()
                        || !p.sdt_appearance.trim().is_empty();
                    let mut rep_extra_items: Vec<String> = Vec::new();
                    let mut sdt_base_id: u32 = 0;
                    if wrap_sdt {
                        let sdt_id = 100_000_000u32 + (bidx as u32) * 137 + 1;
                        sdt_base_id = sdt_id;
                        let mut sdt_pr = String::new();
                        if !p.sdt_alias.trim().is_empty() {
                            sdt_pr.push_str(&format!(
                                r#"<w:alias w:val="{}"/>"#,
                                xml_escape(p.sdt_alias.trim())
                            ));
                        }
                        if !p.sdt_tag.trim().is_empty() {
                            sdt_pr.push_str(&format!(
                                r#"<w:tag w:val="{}"/>"#,
                                xml_escape(p.sdt_tag.trim())
                            ));
                        }
                        sdt_pr.push_str(&format!(r#"<w:id w:val="{sdt_id}"/>"#));
                        match p.sdt_lock.trim() {
                            "sdtLocked" | "contentLocked" | "sdtContentLocked" | "unlocked" => {
                                sdt_pr.push_str(&format!(
                                    r#"<w:lock w:val="{}"/>"#,
                                    p.sdt_lock.trim()
                                ));
                            }
                            _ => {}
                        }
                        if !p.sdt_placeholder_doc_part.trim().is_empty() {
                            sdt_pr.push_str(&format!(
                                r#"<w:placeholder><w:docPart w:val="{}"/></w:placeholder>"#,
                                xml_escape(p.sdt_placeholder_doc_part.trim())
                            ));
                        }
                        if p.sdt_showing_placeholder {
                            sdt_pr.push_str("<w:showingPlcHdr/>");
                        }
                        if !p.sdt_binding_xpath.trim().is_empty() {
                            let pref_attr = if !p.sdt_binding_prefix.trim().is_empty() {
                                let esc_pref = p
                                    .sdt_binding_prefix
                                    .trim()
                                    .replace('&', "&amp;")
                                    .replace('<', "&lt;")
                                    .replace('>', "&gt;")
                                    .replace('"', "&quot;");
                                format!(r#" w:prefixMappings="{esc_pref}""#)
                            } else {
                                String::new()
                            };
                            let sid_clean = if !p.sdt_binding_store_id.trim().is_empty() {
                                p.sdt_binding_store_id.trim().to_string()
                            } else {
                                doc.custom_xml_parts
                                    .first()
                                    .map(|cx| cx.item_id.trim().to_string())
                                    .filter(|s| !s.is_empty())
                                    .unwrap_or_else(|| {
                                        "{B4E8A3C1-9F20-4D7E-A612-000000000001}".to_string()
                                    })
                            };
                            sdt_pr.push_str(&format!(
                                r#"<w:dataBinding{pref_attr} w:xpath="{}" w:storeItemID="{}"/>"#,
                                xml_escape(p.sdt_binding_xpath.trim()),
                                xml_escape(&sid_clean)
                            ));
                        }
                        match sdt_kind_norm.as_str() {
                            "checkbox" => {
                                let chk_val = if p.sdt_checked { "1" } else { "0" };
                                sdt_pr.push_str(&format!(
                                    r#"<w14:checkbox><w14:checked w14:val="{chk_val}"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>"#
                                ));
                                if p_work_runs.is_empty()
                                    || p_work_runs.iter().all(|r| r.text.is_empty())
                                {
                                    p_work_runs = vec![WordRun {
                                        text: if p.sdt_checked {
                                            "☒".to_string()
                                        } else {
                                            "☐".to_string()
                                        },
                                        font_family: "MS Gothic".to_string(),
                                        ..Default::default()
                                    }];
                                }
                            }
                            "dropdown" => {
                                sdt_pr.push_str("<w:dropDownList>");
                                for item in &p.sdt_items {
                                    let it = xml_escape(item.trim());
                                    if !it.is_empty() {
                                        sdt_pr.push_str(&format!(
                                            r#"<w:listItem w:displayText="{it}" w:value="{it}"/>"#
                                        ));
                                    }
                                }
                                sdt_pr.push_str("</w:dropDownList>");
                            }
                            "combobox" => {
                                sdt_pr.push_str("<w:comboBox>");
                                for item in &p.sdt_items {
                                    let it = xml_escape(item.trim());
                                    if !it.is_empty() {
                                        sdt_pr.push_str(&format!(
                                            r#"<w:listItem w:displayText="{it}" w:value="{it}"/>"#
                                        ));
                                    }
                                }
                                sdt_pr.push_str("</w:comboBox>");
                            }
                            "date" => {
                                let dfmt = if p.sdt_date_format.trim().is_empty() {
                                    "yyyy-MM-dd"
                                } else {
                                    p.sdt_date_format.trim()
                                };
                                let first_txt = p.runs.first().map(|r| r.text.trim()).unwrap_or("");
                                let iso = if first_txt.len() == 10
                                    && first_txt.as_bytes()[4] == b'-'
                                    && first_txt.as_bytes()[7] == b'-'
                                {
                                    format!("{first_txt}T00:00:00Z")
                                } else {
                                    "2026-12-05T00:00:00Z".to_string()
                                };
                                sdt_pr.push_str(&format!(
                                    r#"<w:date w:fullDate="{iso}"><w:dateFormat w:val="{}"/><w:lid w:val="en-US"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date>"#,
                                    xml_escape(dfmt)
                                ));
                            }
                            "richtext" => sdt_pr.push_str("<w:richText/>"),
                            "picture" => sdt_pr.push_str("<w:picture/>"),
                            "citation" => sdt_pr.push_str("<w:citation/>"),
                            "bibliography" => sdt_pr.push_str("<w:bibliography/>"),
                            "repeating_section" => {
                                let mut rs_inner = String::new();
                                if !p.sdt_repeating_section_title.trim().is_empty() {
                                    rs_inner.push_str(&format!(
                                        r#"<w15:sectionTitle w:val="{}"/>"#,
                                        xml_escape(p.sdt_repeating_section_title.trim())
                                    ));
                                }
                                if p.sdt_repeating_disallow_insert_delete {
                                    rs_inner.push_str(
                                        r#"<w15:doNotAllowInsertDeleteSection w:val="1"/>"#,
                                    );
                                }
                                if rs_inner.is_empty() {
                                    sdt_pr.push_str("<w15:repeatingSection/>");
                                } else {
                                    sdt_pr.push_str(&format!(
                                        "<w15:repeatingSection>{rs_inner}</w15:repeatingSection>"
                                    ));
                                }
                            }
                            _ if is_repeating_section => {
                                let mut rs_inner = String::new();
                                if !p.sdt_repeating_section_title.trim().is_empty() {
                                    rs_inner.push_str(&format!(
                                        r#"<w15:sectionTitle w:val="{}"/>"#,
                                        xml_escape(p.sdt_repeating_section_title.trim())
                                    ));
                                }
                                if p.sdt_repeating_disallow_insert_delete {
                                    rs_inner.push_str(
                                        r#"<w15:doNotAllowInsertDeleteSection w:val="1"/>"#,
                                    );
                                }
                                if rs_inner.is_empty() {
                                    sdt_pr.push_str("<w15:repeatingSection/>");
                                } else {
                                    sdt_pr.push_str(&format!(
                                        "<w15:repeatingSection>{rs_inner}</w15:repeatingSection>"
                                    ));
                                }
                            }
                            _ => sdt_pr.push_str("<w:text/>"),
                        }
                        let sdt_col = p.sdt_color.trim().trim_start_matches('#');
                        if sdt_col.len() == 6 && sdt_col.chars().all(|c| c.is_ascii_hexdigit()) {
                            sdt_pr.push_str(&format!(
                                r#"<w15:color w:val="{}"/>"#,
                                sdt_col.to_ascii_uppercase()
                            ));
                        }
                        match p.sdt_appearance.trim() {
                            "boundingBox" | "tags" | "hidden" => {
                                sdt_pr.push_str(&format!(
                                    r#"<w15:appearance w15:val="{}"/>"#,
                                    p.sdt_appearance.trim()
                                ));
                            }
                            _ => {}
                        }
                        body.push_str(&format!(
                            r#"<w:sdt><w:sdtPr>{sdt_pr}</w:sdtPr><w:sdtContent>"#
                        ));
                        if is_repeating_section {
                            let existing_txt: String =
                                p_work_runs.iter().map(|r| r.text.as_str()).collect();
                            if !p.sdt_repeating_items.is_empty() {
                                if existing_txt.is_empty() {
                                    p_work_runs = vec![WordRun {
                                        text: p.sdt_repeating_items[0].clone(),
                                        ..Default::default()
                                    }];
                                    rep_extra_items = p.sdt_repeating_items[1..].to_vec();
                                } else if existing_txt == p.sdt_repeating_items[0] {
                                    rep_extra_items = p.sdt_repeating_items[1..].to_vec();
                                } else {
                                    rep_extra_items = p.sdt_repeating_items.clone();
                                }
                            }
                            let item0_id = sdt_base_id + 1;
                            body.push_str(&format!(
                                r#"<w:sdt><w:sdtPr><w:id w:val="{item0_id}"/><w15:repeatingSectionItem/></w:sdtPr><w:sdtContent>"#
                            ));
                        }
                    }
                    body.push_str("<w:p>");
                    let p_shd = p.shading.trim().trim_start_matches('#');
                    let p_shd_pat = p.shading_pattern.trim();
                    let has_p_shd = (!p_shd.is_empty() && !p_shd.eq_ignore_ascii_case("ffffff"))
                        || !p_shd_pat.is_empty();
                    let p_bdr = p.border_color.trim().trim_start_matches('#');
                    let has_p_bdr = !p_bdr.is_empty() || p.border_between || p.border_bar;
                    let has_line_sp = p.line_spacing_exact_twips > 0
                        || p.line_spacing_at_least_twips > 0
                        || (p.line_spacing_pct > 0 && p.line_spacing_pct != 100);
                    let has_spacing = has_line_sp
                        || p.space_before_twips > 0
                        || p.space_after_twips > 0
                        || p.space_before_auto
                        || p.space_after_auto;
                    let has_ind = p.indent_twips > 0
                        || p.right_indent_twips > 0
                        || p.first_line_twips > 0
                        || p.hanging_twips > 0;
                    let has_tabs = p.right_tab_pos_twips > 0 || !p.tab_stops.is_empty();
                    let p_sect_brk = p.section_break.trim();
                    let has_mid_sect = matches!(
                        p_sect_brk,
                        "nextPage" | "continuous" | "evenPage" | "oddPage"
                    );
                    if !p.style_id.is_empty()
                        || !p.align.is_empty()
                        || !p.list_kind.is_empty()
                        || p.keep_with_next
                        || p.keep_lines_together
                        || p.widow_control
                        || inline_drop_cap >= 2
                        || p.page_break_before
                        || p.suppress_line_numbers
                        || p.suppress_auto_hyphens
                        || p.mirror_indents
                        || p.contextual_spacing
                        || has_ind
                        || has_spacing
                        || has_p_shd
                        || has_p_bdr
                        || has_tabs
                        || (1..=9).contains(&p.outline_level)
                        || p.rtl
                        || p.disable_grid_snap
                        || !p.text_alignment.trim().is_empty()
                        || p.disable_kinsoku
                        || p.disable_word_wrap
                        || p.disable_overflow_punct
                        || p.disable_auto_space_de
                        || p.disable_auto_space_dn
                        || p.disable_adjust_right_ind
                        || p.top_line_punct
                        || has_mid_sect
                        || !p.ppr_change_author.trim().is_empty()
                        || p.collapsed
                        || !p.numbering_change_author.trim().is_empty()
                    {
                        body.push_str("<w:pPr>");
                        if !p.style_id.is_empty() {
                            body.push_str(&format!(
                                r#"<w:pStyle w:val="{}"/>"#,
                                xml_escape(&p.style_id)
                            ));
                        }
                        if p.keep_with_next {
                            body.push_str("<w:keepNext/>");
                        }
                        if p.keep_lines_together {
                            body.push_str("<w:keepLines/>");
                        }
                        if p.page_break_before {
                            body.push_str("<w:pageBreakBefore/>");
                        }
                        if inline_drop_cap >= 2 {
                            body.push_str(&format!(
                                r#"<w:framePr w:dropCap="drop" w:lines="{inline_drop_cap}" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>"#
                            ));
                        }
                        if p.widow_control {
                            body.push_str("<w:widowControl/>");
                        }
                        if !p.list_kind.is_empty() || !p.numbering_change_author.trim().is_empty() {
                            let nid = if p.list_kind == "bullet" { "1" } else { "2" };
                            let ilvl = p.list_level.min(3);
                            let nc_xml = if !p.numbering_change_author.trim().is_empty() {
                                let nc_id = rev_id_seq;
                                rev_id_seq += 1;
                                let nc_date = if p.numbering_change_date.trim().is_empty() {
                                    "2026-12-06T00:00:00Z"
                                } else {
                                    p.numbering_change_date.trim()
                                };
                                let nc_orig = if p.numbering_change_original.trim().is_empty() {
                                    "%1:1:0:."
                                } else {
                                    p.numbering_change_original.trim()
                                };
                                format!(
                                    r#"<w:numberingChange w:id="{nc_id}" w:author="{}" w:date="{}" w:original="{}"/>"#,
                                    xml_escape(p.numbering_change_author.trim()),
                                    xml_escape(nc_date),
                                    xml_escape(nc_orig)
                                )
                            } else {
                                String::new()
                            };
                            body.push_str(&format!(
                                r#"<w:numPr><w:ilvl w:val="{ilvl}"/><w:numId w:val="{nid}"/>{nc_xml}</w:numPr>"#
                            ));
                        }
                        if p.suppress_line_numbers {
                            body.push_str("<w:suppressLineNumbers/>");
                        }
                        if p.suppress_auto_hyphens {
                            body.push_str("<w:suppressAutoHyphens/>");
                        }
                        if p.disable_kinsoku {
                            body.push_str(r#"<w:kinsoku w:val="0"/>"#);
                        }
                        if p.disable_word_wrap {
                            body.push_str(r#"<w:wordWrap w:val="0"/>"#);
                        }
                        if p.disable_overflow_punct {
                            body.push_str(r#"<w:overflowPunct w:val="0"/>"#);
                        }
                        if p.top_line_punct {
                            body.push_str("<w:topLinePunct/>");
                        }
                        if p.disable_auto_space_de {
                            body.push_str(r#"<w:autoSpaceDE w:val="0"/>"#);
                        }
                        if p.disable_auto_space_dn {
                            body.push_str(r#"<w:autoSpaceDN w:val="0"/>"#);
                        }
                        if p.disable_adjust_right_ind {
                            body.push_str(r#"<w:adjustRightInd w:val="0"/>"#);
                        }
                        if p.mirror_indents {
                            body.push_str("<w:mirrorIndents/>");
                        }
                        if p.contextual_spacing {
                            body.push_str("<w:contextualSpacing/>");
                        }
                        if p.disable_grid_snap {
                            body.push_str(r#"<w:snapToGrid w:val="0"/>"#);
                        }
                        if has_p_bdr {
                            let bh = xml_escape(if p_bdr.is_empty() { "185ABD" } else { p_bdr });
                            let bstyle = match p.border_style.trim().to_ascii_lowercase().as_str() {
                                "double" => "double",
                                "dashed" | "dash" => "dashed",
                                "dotted" | "dot" => "dotted",
                                _ => "single",
                            };
                            body.push_str("<w:pBdr>");
                            if p.border_bottom_only {
                                body.push_str(&format!(
                                    r#"<w:bottom w:val="{bstyle}" w:sz="12" w:space="1" w:color="{bh}"/>"#
                                ));
                            } else if !p_bdr.is_empty() {
                                body.push_str(&format!(
                                    r#"<w:top w:val="{bstyle}" w:sz="8" w:space="1" w:color="{bh}"/><w:left w:val="{bstyle}" w:sz="8" w:space="4" w:color="{bh}"/><w:bottom w:val="{bstyle}" w:sz="8" w:space="1" w:color="{bh}"/><w:right w:val="{bstyle}" w:sz="8" w:space="4" w:color="{bh}"/>"#
                                ));
                            }
                            if p.border_between {
                                body.push_str(&format!(
                                    r#"<w:between w:val="{bstyle}" w:sz="4" w:space="1" w:color="{bh}"/>"#
                                ));
                            }
                            if p.border_bar {
                                body.push_str(&format!(
                                    r#"<w:bar w:val="{bstyle}" w:sz="8" w:space="4" w:color="{bh}"/>"#
                                ));
                            }
                            body.push_str("</w:pBdr>");
                        }
                        if has_p_shd {
                            if !p_shd_pat.is_empty() {
                                let pat_col =
                                    p.shading_pattern_color.trim().trim_start_matches('#');
                                let col_attr = if pat_col.is_empty() { "auto" } else { pat_col };
                                let fill_attr = if p_shd.is_empty() { "auto" } else { p_shd };
                                body.push_str(&format!(
                                    r#"<w:shd w:val="{}" w:color="{}" w:fill="{}"/>"#,
                                    xml_escape(p_shd_pat),
                                    xml_escape(col_attr),
                                    xml_escape(fill_attr)
                                ));
                            } else {
                                body.push_str(&format!(
                                    r#"<w:shd w:val="clear" w:color="auto" w:fill="{}"/>"#,
                                    xml_escape(p_shd)
                                ));
                            }
                        }
                        if has_tabs {
                            if !p.tab_stops.is_empty() {
                                body.push_str("<w:tabs>");
                                for ts in &p.tab_stops {
                                    if ts.pos_twips > 0 {
                                        let aval = match ts.align.trim() {
                                            "center" | "right" | "decimal" | "bar" | "left" => {
                                                ts.align.trim()
                                            }
                                            _ => "left",
                                        };
                                        let l_attr = match ts.leader.trim() {
                                            "dot" => r#" w:leader="dot""#,
                                            "hyphen" => r#" w:leader="hyphen""#,
                                            "underscore" => r#" w:leader="underscore""#,
                                            "heavy" => r#" w:leader="heavy""#,
                                            "middleDot" => r#" w:leader="middleDot""#,
                                            _ => "",
                                        };
                                        body.push_str(&format!(
                                            r#"<w:tab w:val="{aval}"{l_attr} w:pos="{}"/>"#,
                                            ts.pos_twips
                                        ));
                                    }
                                }
                                body.push_str("</w:tabs>");
                            } else {
                                let leader_attr = match p.right_tab_leader.trim() {
                                    "dot" => r#" w:leader="dot""#,
                                    "hyphen" => r#" w:leader="hyphen""#,
                                    "underscore" => r#" w:leader="underscore""#,
                                    _ => "",
                                };
                                body.push_str(&format!(
                                    r#"<w:tabs><w:tab w:val="right"{leader_attr} w:pos="{}"/></w:tabs>"#,
                                    p.right_tab_pos_twips
                                ));
                            }
                        }
                        if has_spacing {
                            body.push_str("<w:spacing");
                            if p.space_before_twips > 0 {
                                body.push_str(&format!(r#" w:before="{}""#, p.space_before_twips));
                            }
                            if p.space_before_auto {
                                body.push_str(r#" w:beforeAutospacing="1""#);
                            }
                            if p.space_after_twips > 0 {
                                body.push_str(&format!(r#" w:after="{}""#, p.space_after_twips));
                            }
                            if p.space_after_auto {
                                body.push_str(r#" w:afterAutospacing="1""#);
                            }
                            if has_line_sp {
                                if p.line_spacing_exact_twips > 0 {
                                    body.push_str(&format!(
                                        r#" w:line="{}" w:lineRule="exact""#,
                                        p.line_spacing_exact_twips
                                    ));
                                } else if p.line_spacing_at_least_twips > 0 {
                                    body.push_str(&format!(
                                        r#" w:line="{}" w:lineRule="atLeast""#,
                                        p.line_spacing_at_least_twips
                                    ));
                                } else {
                                    let line_240 =
                                        ((p.line_spacing_pct as u64) * 240).div_ceil(100);
                                    body.push_str(&format!(
                                        r#" w:line="{line_240}" w:lineRule="auto""#
                                    ));
                                }
                            }
                            body.push_str("/>");
                        }
                        if has_ind {
                            body.push_str("<w:ind");
                            if p.hanging_twips > 0 {
                                let left_tw = p.indent_twips.max(p.hanging_twips);
                                body.push_str(&format!(
                                    r#" w:left="{left_tw}" w:hanging="{}""#,
                                    p.hanging_twips
                                ));
                            } else {
                                if p.indent_twips > 0 {
                                    body.push_str(&format!(r#" w:left="{}""#, p.indent_twips));
                                }
                                if p.first_line_twips > 0 {
                                    body.push_str(&format!(
                                        r#" w:firstLine="{}""#,
                                        p.first_line_twips
                                    ));
                                }
                            }
                            if p.right_indent_twips > 0 {
                                body.push_str(&format!(r#" w:right="{}""#, p.right_indent_twips));
                            }
                            body.push_str("/>");
                        }
                        if !p.align.is_empty() {
                            body.push_str(&format!(r#"<w:jc w:val="{}"/>"#, xml_escape(&p.align)));
                        }
                        if p.rtl {
                            body.push_str("<w:bidi/>");
                        }
                        let ta_clean = p.text_alignment.trim();
                        if matches!(ta_clean, "top" | "center" | "baseline" | "bottom" | "auto") {
                            body.push_str(&format!(r#"<w:textAlignment w:val="{ta_clean}"/>"#));
                        }
                        if (1..=9).contains(&p.outline_level) {
                            body.push_str(&format!(
                                r#"<w:outlineLvl w:val="{}"/>"#,
                                p.outline_level - 1
                            ));
                        }
                        if p.collapsed {
                            body.push_str("<w15:collapsed/>");
                        }
                        if has_mid_sect {
                            let ps = &doc.page_setup;
                            let (sw, sh) =
                                if p.section_width_twips > 0 && p.section_height_twips > 0 {
                                    (p.section_width_twips, p.section_height_twips)
                                } else if p.section_landscape {
                                    (15840u32, 12240u32)
                                } else {
                                    (12240u32, 15840u32)
                                };
                            let margins = match p.section_margins_twips[..] {
                                [top, right, bottom, left] => [top, right, bottom, left],
                                _ => [
                                    ps.margin_top_twips,
                                    ps.margin_right_twips,
                                    ps.margin_bottom_twips,
                                    ps.margin_left_twips,
                                ],
                            };
                            let s_orient = if p.section_landscape {
                                r#" w:orient="landscape""#
                            } else {
                                ""
                            };
                            let s_cols = if p.section_columns > 1 {
                                format!(
                                    r#"<w:cols w:num="{}" w:space="720"/>"#,
                                    p.section_columns.min(4)
                                )
                            } else {
                                r#"<w:cols w:space="720"/>"#.to_string()
                            };
                            let hdr_d = if ps.header_dist_twips > 0 {
                                ps.header_dist_twips
                            } else {
                                720
                            };
                            let ftr_d = if ps.footer_dist_twips > 0 {
                                ps.footer_dist_twips
                            } else {
                                720
                            };
                            body.push_str(&format!(
                                r#"<w:sectPr>{hf_refs}<w:type w:val="{p_sect_brk}"/><w:pgSz w:w="{sw}" w:h="{sh}"{s_orient}/><w:pgMar w:top="{}" w:right="{}" w:bottom="{}" w:left="{}" w:header="{hdr_d}" w:footer="{ftr_d}"/>{s_cols}</w:sectPr>"#,
                                margins[0], margins[1], margins[2], margins[3]
                            ));
                        }
                        if !p.ppr_change_author.trim().is_empty() {
                            let pc_id = rev_id_seq;
                            rev_id_seq += 1;
                            let pc_date = if p.ppr_change_date.trim().is_empty() {
                                "2026-12-06T00:00:00Z"
                            } else {
                                p.ppr_change_date.trim()
                            };
                            body.push_str(&format!(
                                r#"<w:pPrChange w:id="{pc_id}" w:author="{}" w:date="{}"><w:pPr/></w:pPrChange>"#,
                                xml_escape(p.ppr_change_author.trim()),
                                xml_escape(pc_date)
                            ));
                        }
                        body.push_str("</w:pPr>");
                    }
                    for c in doc.comments.iter().filter(|c| c.block_index == bidx) {
                        body.push_str(&format!(r#"<w:commentRangeStart w:id="{}"/>"#, c.id));
                    }
                    let bm_clean: String = p
                        .bookmark
                        .trim()
                        .chars()
                        .map(|c| {
                            if c.is_alphanumeric() || c == '_' {
                                c
                            } else {
                                '_'
                            }
                        })
                        .collect();
                    let active_bm = if !bm_clean.is_empty() {
                        let id = bm_id_seq;
                        bm_id_seq += 1;
                        body.push_str(&format!(
                            r#"<w:bookmarkStart w:id="{id}" w:name="{}"/>"#,
                            xml_escape(&bm_clean)
                        ));
                        Some(id)
                    } else {
                        None
                    };
                    let perm_grp = p.editable_region_group.trim();
                    let active_perm = if matches!(
                        perm_grp,
                        "everyone" | "editors" | "contributors" | "owners" | "current"
                    ) {
                        let pid = 550000000u32 + (bidx as u32) + 1;
                        body.push_str(&format!(
                            r#"<w:permStart w:id="{pid}" w:edGrp="{perm_grp}"/>"#
                        ));
                        Some(pid)
                    } else {
                        None
                    };
                    if p.is_toc {
                        body.push_str(
                            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \o "1-3" \h \z \u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
                        );
                    } else if p.is_index {
                        body.push_str(
                            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> INDEX \c "2" \z "1033" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
                        );
                    }
                    let cap_kind = p.caption_kind.trim();
                    let mut caption_emitted = false;
                    let caption_seq_val = if !cap_kind.is_empty() {
                        let entry = caption_seqs.entry(cap_kind.to_string()).or_insert(0);
                        *entry += 1;
                        *entry
                    } else {
                        0
                    };
                    for run in &p_work_runs {
                        let ff_kind = run.form_field_type.trim().to_ascii_lowercase();
                        if matches!(ff_kind.as_str(), "text" | "checkbox" | "dropdown") {
                            let ff_bid = bm_id_seq;
                            bm_id_seq += 1;
                            let raw_nm = if run.form_field_name.trim().is_empty() {
                                format!("FormField{ff_bid}")
                            } else {
                                run.form_field_name.trim().to_string()
                            };
                            let ff_name: String = raw_nm
                                .chars()
                                .map(|c| {
                                    if c.is_alphanumeric() || c == '_' {
                                        c
                                    } else {
                                        '_'
                                    }
                                })
                                .collect();
                            let ff_name_esc = xml_escape(&ff_name);
                            match ff_kind.as_str() {
                                "text" => {
                                    let def_val = if !run.form_field_default.is_empty() {
                                        run.form_field_default.as_str()
                                    } else {
                                        run.text.as_str()
                                    };
                                    let res_val = if !run.text.is_empty() {
                                        run.text.as_str()
                                    } else {
                                        def_val
                                    };
                                    let def_xml = if !def_val.is_empty() {
                                        format!(r#"<w:default w:val="{}"/>"#, xml_escape(def_val))
                                    } else {
                                        String::new()
                                    };
                                    body.push_str(&format!(
                                        r#"<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="{ff_name_esc}"/><w:enabled/><w:calcOnExit w:val="0"/><w:textInput>{def_xml}</w:textInput></w:ffData></w:fldChar></w:r><w:bookmarkStart w:id="{ff_bid}" w:name="{ff_name_esc}"/><w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:noProof/></w:rPr><w:t xml:space="preserve">{}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:bookmarkEnd w:id="{ff_bid}"/>"#,
                                        xml_escape(res_val)
                                    ));
                                }
                                "checkbox" => {
                                    let chk_xml = if run.form_field_checked {
                                        "<w:checked/>"
                                    } else {
                                        r#"<w:checked w:val="0"/>"#
                                    };
                                    body.push_str(&format!(
                                        r#"<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="{ff_name_esc}"/><w:enabled/><w:calcOnExit w:val="0"/><w:checkBox><w:sizeAuto/><w:default w:val="0"/>{chk_xml}</w:checkBox></w:ffData></w:fldChar></w:r><w:bookmarkStart w:id="{ff_bid}" w:name="{ff_name_esc}"/><w:r><w:instrText xml:space="preserve"> FORMCHECKBOX </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:bookmarkEnd w:id="{ff_bid}"/>"#
                                    ));
                                }
                                "dropdown" => {
                                    let res_idx =
                                        run.form_field_default.trim().parse::<usize>().unwrap_or(0);
                                    let mut entries_xml = String::new();
                                    for opt in &run.form_field_options {
                                        if !opt.trim().is_empty() {
                                            entries_xml.push_str(&format!(
                                                r#"<w:listEntry w:val="{}"/>"#,
                                                xml_escape(opt.trim())
                                            ));
                                        }
                                    }
                                    body.push_str(&format!(
                                        r#"<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="{ff_name_esc}"/><w:enabled/><w:calcOnExit w:val="0"/><w:ddList><w:result w:val="{res_idx}"/>{entries_xml}</w:ddList></w:ffData></w:fldChar></w:r><w:bookmarkStart w:id="{ff_bid}" w:name="{ff_name_esc}"/><w:r><w:instrText xml:space="preserve"> FORMDROPDOWN </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:bookmarkEnd w:id="{ff_bid}"/>"#
                                    ));
                                }
                                _ => {}
                            }
                            continue;
                        }
                        if !cap_kind.is_empty() && !caption_emitted && !run.text.is_empty() {
                            if let Some((prefix, num_str, suffix)) =
                                split_caption_number(&run.text, caption_seq_val)
                            {
                                caption_emitted = true;
                                if !prefix.is_empty() {
                                    body.push_str(&format!(
                                        r#"<w:r><w:t xml:space="preserve">{}</w:t></w:r>"#,
                                        xml_escape(&prefix)
                                    ));
                                }
                                body.push_str(&format!(
                                    r#"<w:fldSimple w:instr=" SEQ {} \* ARABIC \* MERGEFORMAT "><w:r><w:rPr><w:noProof/></w:rPr><w:t>{}</w:t></w:r></w:fldSimple>"#,
                                    xml_escape(cap_kind),
                                    xml_escape(&num_str)
                                ));
                                if !suffix.is_empty() {
                                    body.push_str(&format!(
                                        r#"<w:r><w:t xml:space="preserve">{}</w:t></w:r>"#,
                                        xml_escape(&suffix)
                                    ));
                                }
                                continue;
                            }
                        }
                        let hl_trim = run.hyperlink.trim();
                        let internal_anchor = hl_trim
                            .strip_prefix('#')
                            .map(str::trim)
                            .filter(|s| !s.is_empty());
                        let hl_rid = if internal_anchor.is_none() {
                            hyperlink_rids.get(hl_trim)
                        } else {
                            None
                        };
                        let hl_tip_attr = if !run.hyperlink_tooltip.trim().is_empty() {
                            format!(
                                r#" w:tooltip="{}""#,
                                xml_escape(run.hyperlink_tooltip.trim())
                            )
                        } else {
                            String::new()
                        };
                        if let Some(anc) = internal_anchor {
                            body.push_str(&format!(
                                r#"<w:hyperlink w:anchor="{}"{hl_tip_attr} w:history="1">"#,
                                xml_escape(anc)
                            ));
                        } else if let Some(rid) = hl_rid {
                            body.push_str(&format!(
                                r#"<w:hyperlink r:id="{rid}"{hl_tip_attr} w:history="1">"#
                            ));
                        }
                        let ref_tgt = run.ref_target.trim();
                        let pageref_tgt = run.pageref_target.trim();
                        let doc_fld_kind = run.doc_field.trim().to_ascii_uppercase();
                        let has_doc_fld = matches!(
                            doc_fld_kind.as_str(),
                            "NUMWORDS" | "NUMCHARS" | "AUTHOR" | "TITLE"
                        );
                        if !pageref_tgt.is_empty() {
                            body.push_str(&format!(
                                r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGEREF {} \h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
                                xml_escape(pageref_tgt)
                            ));
                        } else if !ref_tgt.is_empty() {
                            body.push_str(&format!(
                                r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF {} \h \* MERGEFORMAT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
                                xml_escape(ref_tgt)
                            ));
                        } else if has_doc_fld {
                            body.push_str(&format!(
                                r#"<w:fldSimple w:instr=" {doc_fld_kind} \* MERGEFORMAT ">"#
                            ));
                        }
                        let rev_tag = match run.revision.as_str() {
                            "ins" => Some(("w:ins", "w:t", None)),
                            "del" => Some(("w:del", "w:delText", None)),
                            "moveFrom" => Some((
                                "w:moveFrom",
                                "w:t",
                                Some(("w:moveFromRangeStart", "w:moveFromRangeEnd")),
                            )),
                            "moveTo" => Some((
                                "w:moveTo",
                                "w:t",
                                Some(("w:moveToRangeStart", "w:moveToRangeEnd")),
                            )),
                            _ => None,
                        };
                        let mut move_range_end_xml = String::new();
                        if let Some((wrap, _, range_tags)) = rev_tag {
                            let rev_auth = if run.revision_author.trim().is_empty() {
                                "HMS-EDOC"
                            } else {
                                run.revision_author.trim()
                            };
                            let rev_dt = if run.revision_date.trim().is_empty() {
                                "2026-12-05T00:00:00Z"
                            } else {
                                run.revision_date.trim()
                            };
                            if let Some((r_start, r_end)) = range_tags {
                                let rng_id = rev_id_seq;
                                rev_id_seq += 1;
                                let mv_name = if run.move_group_name.trim().is_empty() {
                                    format!("move_hms_{rng_id}")
                                } else {
                                    run.move_group_name.trim().to_string()
                                };
                                body.push_str(&format!(
                                    r#"<{r_start} w:id="{rng_id}" w:author="{}" w:date="{}" w:name="{}"/>"#,
                                    xml_escape(rev_auth),
                                    xml_escape(rev_dt),
                                    xml_escape(&mv_name)
                                ));
                                move_range_end_xml = format!(r#"<{r_end} w:id="{rng_id}"/>"#);
                            }
                            body.push_str(&format!(
                                r#"<{wrap} w:id="{rev_id_seq}" w:author="{}" w:date="{}">"#,
                                xml_escape(rev_auth),
                                xml_escape(rev_dt)
                            ));
                            rev_id_seq += 1;
                        }
                        let ruby_txt = run.ruby_text.trim();
                        if !ruby_txt.is_empty() {
                            let r_align = match run.ruby_align.trim() {
                                "distributeLetter" | "distributeSpace" | "left" | "right"
                                | "rightVertical" => run.ruby_align.trim(),
                                _ => "center",
                            };
                            let r_hps = if run.ruby_hps >= 4 {
                                run.ruby_hps.min(72)
                            } else {
                                10
                            };
                            let base_hps = if run.font_size_pt > 0.0 {
                                (run.font_size_pt * 2.0).round() as u32
                            } else {
                                22
                            };
                            body.push_str(&format!(
                                r#"<w:ruby><w:rubyPr><w:rubyAlign w:val="{r_align}"/><w:hps w:val="{r_hps}"/><w:hpsRaise w:val="{base_hps}"/><w:hpsBaseText w:val="{base_hps}"/><w:lid w:val="ja-JP"/></w:rubyPr><w:rt><w:r><w:rPr><w:sz w:val="{r_hps}"/></w:rPr><w:t xml:space="preserve">{}</w:t></w:r></w:rt><w:rubyBase>"#,
                                xml_escape(ruby_txt)
                            ));
                        }
                        body.push_str("<w:r>");
                        if !run.char_style_id.trim().is_empty()
                            || run.bold
                            || run.italic
                            || run.all_caps
                            || run.small_caps
                            || run.underline
                            || !run.underline_style.is_empty()
                            || !run.underline_color.trim().is_empty()
                            || run.strike
                            || run.double_strike
                            || run.outline
                            || run.shadow
                            || run.emboss
                            || run.imprint
                            || (run.scale_pct > 0 && run.scale_pct != 100)
                            || run.position_half_pt != 0
                            || run.kern_half_pt > 0
                            || !run.emphasis_mark.trim().is_empty()
                            || !run.char_border_color.trim().is_empty()
                            || !run.char_border_style.trim().is_empty()
                            || run.rtl
                            || run.hidden
                            || run.web_hidden
                            || run.no_proof
                            || run.spec_vanish
                            || !run.text_anim_effect.trim().is_empty()
                            || !run.ligatures.trim().is_empty()
                            || !run.num_form.trim().is_empty()
                            || !run.num_spacing.trim().is_empty()
                            || run.stylistic_set > 0
                            || !run.east_asian_combine_brackets.trim().is_empty()
                            || run.fit_text_twips > 0
                            || !run.lang.trim().is_empty()
                            || run.char_spacing_twips != 0
                            || run.superscript
                            || run.subscript
                            || !run.font_family.is_empty()
                            || run.font_size_pt > 0.0
                            || !run.color.is_empty()
                            || !run.highlight.is_empty()
                            || !run.shading.trim().is_empty()
                            || !run.glow_color.trim().is_empty()
                            || !run.text_outline_color.trim().is_empty()
                            || run.text_shadow_w14
                            || !run.font_cs.trim().is_empty()
                            || run.bold_cs
                            || run.italic_cs
                            || !run.rpr_change_author.trim().is_empty()
                        {
                            body.push_str("<w:rPr>");
                            if !run.char_style_id.trim().is_empty() {
                                body.push_str(&format!(
                                    r#"<w:rStyle w:val="{}"/>"#,
                                    xml_escape(run.char_style_id.trim())
                                ));
                            }
                            if !run.font_family.is_empty() || !run.font_cs.trim().is_empty() {
                                body.push_str("<w:rFonts");
                                if !run.font_family.is_empty() {
                                    let ff = xml_escape(&run.font_family);
                                    body.push_str(&format!(r#" w:ascii="{ff}" w:hAnsi="{ff}""#));
                                }
                                if !run.font_cs.trim().is_empty() {
                                    body.push_str(&format!(
                                        r#" w:cs="{}""#,
                                        xml_escape(run.font_cs.trim())
                                    ));
                                }
                                body.push_str("/>");
                            }
                            // A run with its own size carries its full format, so where the
                            // paragraph style says otherwise the difference is written out
                            let explicit = run.font_size_pt > 0.0;
                            let style = p.style_id.as_str();
                            if run.bold {
                                body.push_str("<w:b/>");
                            } else if explicit
                                && matches!(style, "Title" | "Heading1" | "Heading2" | "Heading3")
                            {
                                body.push_str(r#"<w:b w:val="0"/>"#);
                            }
                            if run.bold_cs {
                                body.push_str("<w:bCs/>");
                            }
                            if run.italic {
                                body.push_str("<w:i/>");
                            } else if explicit && matches!(style, "Subtitle" | "Quote") {
                                body.push_str(r#"<w:i w:val="0"/>"#);
                            }
                            if run.italic_cs {
                                body.push_str("<w:iCs/>");
                            }
                            if run.all_caps {
                                body.push_str("<w:caps/>");
                            } else if run.small_caps {
                                body.push_str("<w:smallCaps/>");
                            }
                            if run.double_strike {
                                body.push_str("<w:dstrike/>");
                            } else if run.strike {
                                body.push_str("<w:strike/>");
                            }
                            if run.outline {
                                body.push_str("<w:outline/>");
                            }
                            if run.shadow {
                                body.push_str("<w:shadow/>");
                            }
                            if run.emboss {
                                body.push_str("<w:emboss/>");
                            }
                            if run.imprint {
                                body.push_str("<w:imprint/>");
                            }
                            if run.no_proof {
                                body.push_str("<w:noProof/>");
                            }
                            if run.hidden {
                                body.push_str("<w:vanish/>");
                            }
                            if run.web_hidden {
                                body.push_str("<w:webHidden/>");
                            }
                            if !run.color.is_empty() {
                                let hex = run.color.trim_start_matches('#');
                                body.push_str(&format!(
                                    r#"<w:color w:val="{}"/>"#,
                                    xml_escape(hex)
                                ));
                            } else if explicit
                                && matches!(
                                    style,
                                    "Title"
                                        | "Subtitle"
                                        | "Heading1"
                                        | "Heading2"
                                        | "Heading3"
                                        | "Quote"
                                )
                            {
                                body.push_str(r#"<w:color w:val="auto"/>"#);
                            }
                            if run.char_spacing_twips != 0 {
                                body.push_str(&format!(
                                    r#"<w:spacing w:val="{}"/>"#,
                                    run.char_spacing_twips
                                ));
                            }
                            if run.scale_pct > 0 && run.scale_pct != 100 {
                                body.push_str(&format!(
                                    r#"<w:w w:val="{}"/>"#,
                                    run.scale_pct.clamp(10, 600)
                                ));
                            }
                            if run.position_half_pt != 0 {
                                body.push_str(&format!(
                                    r#"<w:position w:val="{}"/>"#,
                                    run.position_half_pt
                                ));
                            }
                            if run.kern_half_pt > 0 {
                                body.push_str(&format!(
                                    r#"<w:kern w:val="{}"/>"#,
                                    run.kern_half_pt
                                ));
                            }
                            if run.font_size_pt > 0.0 {
                                let half_pt = (run.font_size_pt * 2.0).round() as u32;
                                body.push_str(&format!(
                                    r#"<w:sz w:val="{half_pt}"/><w:szCs w:val="{half_pt}"/>"#
                                ));
                            }
                            if !run.highlight.is_empty() {
                                body.push_str(&format!(
                                    r#"<w:highlight w:val="{}"/>"#,
                                    xml_escape(&run.highlight)
                                ));
                            }
                            let ustyle = run.underline_style.trim().to_ascii_lowercase();
                            let ucol_clean = run.underline_color.trim().trim_start_matches('#');
                            let ucol_attr = if ucol_clean.len() == 6
                                && ucol_clean.chars().all(|c| c.is_ascii_hexdigit())
                            {
                                format!(r#" w:color="{}""#, ucol_clean.to_ascii_uppercase())
                            } else {
                                String::new()
                            };
                            if !ustyle.is_empty() && ustyle != "none" {
                                let wval = match ustyle.as_str() {
                                    "double" => "double",
                                    "dotted" => "dotted",
                                    "dashed" | "dash" => "dash",
                                    "wave" | "wavy" => "wave",
                                    _ => "single",
                                };
                                body.push_str(&format!(r#"<w:u w:val="{wval}"{ucol_attr}/>"#));
                            } else if run.underline || !ucol_attr.is_empty() {
                                body.push_str(&format!(r#"<w:u w:val="single"{ucol_attr}/>"#));
                            }
                            let cb_style = run.char_border_style.trim();
                            let cb_col = run.char_border_color.trim().trim_start_matches('#');
                            if !cb_style.is_empty() || !cb_col.is_empty() {
                                let st = match cb_style {
                                    "double" | "dashed" | "dotted" => cb_style,
                                    _ => "single",
                                };
                                let col = if cb_col.is_empty() { "1F4E79" } else { cb_col };
                                let sz = if run.char_border_sz > 0 {
                                    run.char_border_sz
                                } else {
                                    6
                                };
                                body.push_str(&format!(
                                    r#"<w:bdr w:val="{st}" w:sz="{sz}" w:space="0" w:color="{}"/>"#,
                                    xml_escape(col)
                                ));
                            }
                            let rshd = run.shading.trim().trim_start_matches('#');
                            if !rshd.is_empty() && !rshd.eq_ignore_ascii_case("auto") {
                                body.push_str(&format!(
                                    r#"<w:shd w:val="clear" w:color="auto" w:fill="{}"/>"#,
                                    xml_escape(rshd)
                                ));
                            }
                            if run.fit_text_twips > 0 {
                                let ft_id = fit_text_id_seq;
                                fit_text_id_seq += 1;
                                body.push_str(&format!(
                                    r#"<w:fitText w:val="{}" w:id="{ft_id}"/>"#,
                                    run.fit_text_twips.clamp(20, 31680)
                                ));
                            }
                            if run.superscript {
                                body.push_str(r#"<w:vertAlign w:val="superscript"/>"#);
                            } else if run.subscript {
                                body.push_str(r#"<w:vertAlign w:val="subscript"/>"#);
                            }
                            if run.rtl {
                                body.push_str("<w:rtl/>");
                            }
                            let em = run.emphasis_mark.trim();
                            if !em.is_empty() && !em.eq_ignore_ascii_case("none") {
                                let em_val = match em {
                                    "comma" => "comma",
                                    "circle" => "circle",
                                    "underDot" => "underDot",
                                    _ => "dot",
                                };
                                body.push_str(&format!(r#"<w:em w:val="{em_val}"/>"#));
                            }
                            if !run.lang.trim().is_empty() {
                                body.push_str(&format!(
                                    r#"<w:lang w:val="{}"/>"#,
                                    xml_escape(run.lang.trim())
                                ));
                            }
                            let eac = run.east_asian_combine_brackets.trim();
                            if !eac.is_empty() || run.east_asian_combine || run.east_asian_vert {
                                let mut ea_attrs = String::new();
                                if !eac.is_empty() || run.east_asian_combine {
                                    ea_attrs.push_str(r#" w:combine="1""#);
                                    if matches!(eac, "round" | "square" | "angle" | "curly") {
                                        ea_attrs
                                            .push_str(&format!(r#" w:combineBrackets="{eac}""#));
                                    }
                                }
                                if run.east_asian_vert {
                                    ea_attrs.push_str(r#" w:vert="1""#);
                                }
                                body.push_str(&format!("<w:eastAsianLayout{ea_attrs}/>"));
                            }
                            if run.spec_vanish {
                                body.push_str("<w:specVanish/>");
                            }
                            let eff = run.text_anim_effect.trim();
                            if matches!(
                                eff,
                                "shimmer"
                                    | "sparkleText"
                                    | "blinkBackground"
                                    | "antsRed"
                                    | "lasVegasLights"
                                    | "marchingBlackAnts"
                            ) {
                                body.push_str(&format!(r#"<w:effect w:val="{eff}"/>"#));
                            }
                            // Word 16 w14 text effects (MS-DOCX order: textOutline -> textFill -> shadow -> reflection -> glow -> ligatures -> numForm -> numSpacing -> stylisticSets -> cntxtAlts)
                            let ocol = run.text_outline_color.trim().trim_start_matches('#');
                            if !ocol.is_empty() {
                                let ow_pt = if run.text_outline_pt > 0.0 {
                                    run.text_outline_pt
                                } else {
                                    1.25
                                };
                                let w_emu = (ow_pt * 12700.0).round() as u64;
                                body.push_str(&format!(
                                    r#"<w14:textOutline w14:w="{w_emu}" w14:cap="rnd" w14:cmpd="sng" w14:algn="ctr"><w14:solidFill><w14:srgbClr w14:val="{}"/></w14:solidFill><w14:prstDash w14:val="solid"/><w14:bevel/></w14:textOutline>"#,
                                    xml_escape(&ocol.to_ascii_uppercase())
                                ));
                            }
                            let tf_s = run.text_fill_gradient_start.trim().trim_start_matches('#');
                            let tf_e = run.text_fill_gradient_end.trim().trim_start_matches('#');
                            if tf_s.len() == 6
                                && tf_s.chars().all(|c| c.is_ascii_hexdigit())
                                && tf_e.len() == 6
                                && tf_e.chars().all(|c| c.is_ascii_hexdigit())
                            {
                                let ang_deg = if run.text_fill_gradient_angle_deg.abs() > 0.01 {
                                    run.text_fill_gradient_angle_deg.rem_euclid(360.0)
                                } else {
                                    90.0
                                };
                                let ang_units = (ang_deg * 60000.0).round() as u32;
                                body.push_str(&format!(
                                    r#"<w14:textFill><w14:gradFill><w14:gsLst><w14:gs w14:pos="0"><w14:srgbClr w14:val="{}"/></w14:gs><w14:gs w14:pos="100000"><w14:srgbClr w14:val="{}"/></w14:gs></w14:gsLst><w14:lin w14:ang="{ang_units}" w14:scaled="0"/></w14:gradFill></w14:textFill>"#,
                                    tf_s.to_ascii_uppercase(),
                                    tf_e.to_ascii_uppercase()
                                ));
                            }
                            if run.text_shadow_w14 {
                                body.push_str(
                                    r#"<w14:shadow w14:blurRad="63500" w14:dist="37350" w14:dir="2700000" w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="b"><w14:srgbClr w14:val="000000"/></w14:shadow>"#,
                                );
                            }
                            if run.reflection {
                                let blur_pt = if run.reflection_blur_pt > 0.0 {
                                    run.reflection_blur_pt
                                } else {
                                    0.5
                                };
                                let blur_emu = (blur_pt * 12700.0).round() as u64;
                                let dist_emu =
                                    (run.reflection_distance_pt.max(0.0) * 12700.0).round() as u64;
                                let st_a = if (1..=100).contains(&run.reflection_alpha_pct) {
                                    run.reflection_alpha_pct * 1000
                                } else {
                                    55000
                                };
                                body.push_str(&format!(
                                    r#"<w14:reflection w14:blurRad="{blur_emu}" w14:stA="{st_a}" w14:stPos="0" w14:endA="300" w14:endPos="45500" w14:dist="{dist_emu}" w14:dir="5400000" w14:fadeDir="5400000" w14:sx="100000" w14:sy="-100000" w14:kx="0" w14:ky="0" w14:algn="bl"/>"#
                                ));
                            }
                            let gcol = run.glow_color.trim().trim_start_matches('#');
                            if !gcol.is_empty() {
                                let grad_pt = if run.glow_radius_pt > 0.0 {
                                    run.glow_radius_pt
                                } else {
                                    8.0
                                };
                                let rad_emu = (grad_pt * 12700.0).round() as u64;
                                body.push_str(&format!(
                                    r#"<w14:glow w14:rad="{rad_emu}"><w14:srgbClr w14:val="{}"/></w14:glow>"#,
                                    xml_escape(&gcol.to_ascii_uppercase())
                                ));
                            }
                            let lig = run.ligatures.trim();
                            if !lig.is_empty() {
                                body.push_str(&format!(
                                    r#"<w14:ligatures w14:val="{}"/>"#,
                                    xml_escape(lig)
                                ));
                            }
                            let nf = run.num_form.trim();
                            if matches!(nf, "default" | "lining" | "oldStyle") {
                                body.push_str(&format!(r#"<w14:numForm w14:val="{nf}"/>"#));
                            }
                            let ns = run.num_spacing.trim();
                            if matches!(ns, "default" | "proportional" | "tabular") {
                                body.push_str(&format!(r#"<w14:numSpacing w14:val="{ns}"/>"#));
                            }
                            if (1..=20).contains(&run.stylistic_set) {
                                body.push_str(&format!(
                                    r#"<w14:stylisticSets><w14:styleSet w14:id="{}"/></w14:stylisticSets>"#,
                                    run.stylistic_set
                                ));
                            }
                            if run.contextual_alternates {
                                body.push_str("<w14:cntxtAlts/>");
                            }
                            if !run.rpr_change_author.trim().is_empty() {
                                let rc_id = rev_id_seq;
                                rev_id_seq += 1;
                                let rc_dt = if run.rpr_change_date.trim().is_empty() {
                                    "2026-12-06T00:00:00Z"
                                } else {
                                    run.rpr_change_date.trim()
                                };
                                body.push_str(&format!(
                                    r#"<w:rPrChange w:id="{rc_id}" w:author="{}" w:date="{}"><w:rPr/></w:rPrChange>"#,
                                    xml_escape(run.rpr_change_author.trim()),
                                    xml_escape(rc_dt)
                                ));
                            }
                            body.push_str("</w:rPr>");
                        }
                        if !run.image_name.is_empty() {
                            if let Some(rid) = img_rids.get(&run.image_name) {
                                let or_default =
                                    |px: u32, default| if px == 0 { default } else { px };
                                let cx = u64::from(or_default(run.image_width_px, 120)) * 9525;
                                let cy = u64::from(or_default(run.image_height_px, 90)) * 9525;
                                body.push_str(&format!(
                                    r#"<w:drawing><wp:inline><wp:extent cx="{cx}" cy="{cy}"/><wp:docPr id="{img_id_seq}" name="Picture {img_id_seq}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="{img_id_seq}" name="Picture {img_id_seq}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"#
                                ));
                                img_id_seq += 1;
                            }
                        }
                        if !run.ptab_alignment.trim().is_empty() {
                            let pt_al = match run.ptab_alignment.trim() {
                                "left" | "center" | "right" => run.ptab_alignment.trim(),
                                _ => "right",
                            };
                            let pt_rel = if run.ptab_relative_to.trim() == "indent" {
                                "indent"
                            } else {
                                "margin"
                            };
                            let pt_ldr = match run.ptab_leader.trim() {
                                "dot" | "hyphen" | "underscore" | "middleDot" => {
                                    run.ptab_leader.trim()
                                }
                                _ => "none",
                            };
                            body.push_str(&format!(
                                r#"<w:ptab w:relativeTo="{pt_rel}" w:alignment="{pt_al}" w:leader="{pt_ldr}"/>"#
                            ));
                        }
                        if !run.symbol_font.trim().is_empty() && !run.symbol_char.trim().is_empty()
                        {
                            body.push_str(&format!(
                                r#"<w:sym w:font="{}" w:char="{}"/>"#,
                                xml_escape(run.symbol_font.trim()),
                                xml_escape(run.symbol_char.trim())
                            ));
                        }
                        if run.no_break_hyphen {
                            body.push_str("<w:noBreakHyphen/>");
                        }
                        if run.soft_hyphen {
                            body.push_str("<w:softHyphen/>");
                        }
                        match run.break_type.trim() {
                            "column" => body.push_str(r#"<w:br w:type="column"/>"#),
                            "textWrapping_all" => {
                                body.push_str(r#"<w:br w:type="textWrapping" w:clear="all"/>"#)
                            }
                            _ => {}
                        }
                        if !run.text.is_empty() {
                            let t_tag = rev_tag.map(|(_, t, _)| t).unwrap_or("w:t");
                            if run.text.contains('\t')
                                || run.text.contains('\u{2011}')
                                || run.text.contains('\u{00AD}')
                            {
                                let mut buf = String::new();
                                for ch in run.text.chars() {
                                    if ch == '\t' || ch == '\u{2011}' || ch == '\u{00AD}' {
                                        if !buf.is_empty() {
                                            body.push_str(&format!(
                                                r#"<{t_tag} xml:space="preserve">{}</{t_tag}>"#,
                                                xml_escape(&buf)
                                            ));
                                            buf.clear();
                                        }
                                        if ch == '\t' {
                                            body.push_str("<w:tab/>");
                                        } else if ch == '\u{2011}' {
                                            body.push_str("<w:noBreakHyphen/>");
                                        } else {
                                            body.push_str("<w:softHyphen/>");
                                        }
                                    } else {
                                        buf.push(ch);
                                    }
                                }
                                if !buf.is_empty() {
                                    body.push_str(&format!(
                                        r#"<{t_tag} xml:space="preserve">{}</{t_tag}>"#,
                                        xml_escape(&buf)
                                    ));
                                }
                            } else {
                                body.push_str(&format!(
                                    r#"<{t_tag} xml:space="preserve">{}</{t_tag}>"#,
                                    xml_escape(&run.text)
                                ));
                            }
                        }
                        body.push_str("</w:r>");
                        if !ruby_txt.is_empty() {
                            body.push_str("</w:rubyBase></w:ruby>");
                        }
                        if let Some((wrap, _, _)) = rev_tag {
                            body.push_str(&format!("</{wrap}>"));
                            if !move_range_end_xml.is_empty() {
                                body.push_str(&move_range_end_xml);
                            }
                        }
                        if !pageref_tgt.is_empty() || !ref_tgt.is_empty() {
                            body.push_str(r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#);
                        } else if has_doc_fld {
                            body.push_str("</w:fldSimple>");
                        }
                        if internal_anchor.is_some() || hl_rid.is_some() {
                            body.push_str("</w:hyperlink>");
                        }
                        let xe_clean = run.index_entry_xe.trim();
                        if !xe_clean.is_empty() {
                            let xe_escaped = xml_escape(&xe_clean.replace('"', r#"\""#));
                            body.push_str(&format!(
                                r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> XE "{xe_escaped}" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
                            ));
                        }
                    }
                    if !p.equation_omml.trim().is_empty() {
                        body.push_str(&build_omml_para_xml(&p.equation_omml));
                    }
                    if !cap_kind.is_empty() && !caption_emitted {
                        body.push_str(&format!(
                            r#"<w:fldSimple w:instr=" SEQ {} \* ARABIC \* MERGEFORMAT "><w:r><w:rPr><w:noProof/></w:rPr><w:t>{caption_seq_val}</w:t></w:r></w:fldSimple>"#,
                            xml_escape(cap_kind)
                        ));
                    }
                    if p.is_toc || p.is_index {
                        body.push_str(r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#);
                    }
                    for c in doc.comments.iter().filter(|c| c.block_index == bidx) {
                        body.push_str(&format!(
                            r#"<w:commentRangeEnd w:id="{0}"/><w:r><w:commentReference w:id="{0}"/></w:r>"#,
                            c.id
                        ));
                    }
                    for f in doc.footnotes.iter().filter(|f| f.block_index == bidx) {
                        let fid = f.id.max(1);
                        body.push_str(&format!(
                            r#"<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="{fid}"/></w:r>"#
                        ));
                    }
                    for en in doc.endnotes.iter().filter(|e| e.block_index == bidx) {
                        let eid = en.id.max(1);
                        body.push_str(&format!(
                            r#"<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference w:id="{eid}"/></w:r>"#
                        ));
                    }
                    for tb in doc.text_boxes.iter().filter(|tb| {
                        tb.block_index == bidx || (bidx == 0 && tb.block_index >= doc.blocks.len())
                    }) {
                        let tbid = if tb.id > 0 {
                            tb.id + 5000
                        } else {
                            img_id_seq + 5000
                        };
                        img_id_seq += 1;
                        let tb_name = if tb.name.trim().is_empty() {
                            format!("Text Box {tbid}")
                        } else {
                            tb.name.trim().to_string()
                        };
                        let x_emu = (tb.x_pt.max(0.0) * 12700.0).round() as i64;
                        let y_emu = (tb.y_pt.max(0.0) * 12700.0).round() as i64;
                        let w_emu = (tb.w_pt.max(36.0) * 12700.0).round() as i64;
                        let h_emu = (tb.h_pt.max(24.0) * 12700.0).round() as i64;
                        let fhex = tb.fill_color.trim().trim_start_matches('#');
                        let fill_xml =
                            if fhex.len() == 6 && fhex.chars().all(|c| c.is_ascii_hexdigit()) {
                                format!(
                                    r#"<a:solidFill><a:srgbClr val="{}"/></a:solidFill>"#,
                                    fhex.to_ascii_uppercase()
                                )
                            } else {
                                "<a:noFill/>".to_string()
                            };
                        let bhex = tb.border_color.trim().trim_start_matches('#');
                        let ln_xml = if bhex.len() == 6
                            && bhex.chars().all(|c| c.is_ascii_hexdigit())
                        {
                            format!(
                                r#"<a:ln w="9525"><a:solidFill><a:srgbClr val="{}"/></a:solidFill></a:ln>"#,
                                bhex.to_ascii_uppercase()
                            )
                        } else {
                            r#"<a:ln w="6350"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln>"#.to_string()
                        };
                        let w_pt_s = format!("{:.1}", tb.w_pt.max(36.0));
                        let h_pt_s = format!("{:.1}", tb.h_pt.max(24.0));
                        let x_pt_s = format!("{:.1}", tb.x_pt.max(0.0));
                        let y_pt_s = format!("{:.1}", tb.y_pt.max(0.0));
                        let tb_txt = xml_escape(&tb.text);
                        body.push_str(&format!(
                            r#"<w:r><w:rPr><w:noProof/></w:rPr><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>{x_emu}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>{y_emu}</wp:posOffset></wp:positionV><wp:extent cx="{w_emu}" cy="{h_emu}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="{tbid}" name="{}"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{w_emu}" cy="{h_emu}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{fill_xml}{ln_xml}</wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t xml:space="preserve">{tb_txt}</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr rot="0" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t"><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape style="position:absolute;margin-left:{x_pt_s}pt;margin-top:{y_pt_s}pt;width:{w_pt_s}pt;height:{h_pt_s}pt"><v:textbox><w:txbxContent><w:p><w:r><w:t xml:space="preserve">{tb_txt}</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>"#,
                            xml_escape(&tb_name)
                        ));
                    }
                    if let Some(pid) = active_perm {
                        body.push_str(&format!(r#"<w:permEnd w:id="{pid}"/>"#));
                    }
                    if let Some(id) = active_bm {
                        body.push_str(&format!(r#"<w:bookmarkEnd w:id="{id}"/>"#));
                    }
                    body.push_str("</w:p>");
                    if wrap_sdt {
                        if is_repeating_section {
                            body.push_str("</w:sdtContent></w:sdt>");
                            for (ri, item_txt) in rep_extra_items.iter().enumerate() {
                                let iid = sdt_base_id + 2 + (ri as u32);
                                body.push_str(&format!(
                                    r#"<w:sdt><w:sdtPr><w:id w:val="{iid}"/><w15:repeatingSectionItem/></w:sdtPr><w:sdtContent><w:p><w:r><w:t xml:space="preserve">{}</w:t></w:r></w:p></w:sdtContent></w:sdt>"#,
                                    xml_escape(item_txt)
                                ));
                            }
                        }
                        body.push_str("</w:sdtContent></w:sdt>");
                    }
                }
                WordBlock::Table(tbl) => {
                    let avail_twips = doc
                        .page_setup
                        .width_twips
                        .saturating_sub(
                            doc.page_setup.margin_left_twips + doc.page_setup.margin_right_twips,
                        )
                        .max(2880);
                    let ncols = tbl
                        .rows
                        .iter()
                        .map(|r| r.iter().map(|c| c.col_span.max(1) as usize).sum::<usize>())
                        .max()
                        .unwrap_or(1)
                        .max(1);
                    let col_w = (avail_twips / (ncols as u32)).max(720);
                    let col_widths: Vec<u32> = (0..ncols)
                        .map(|ci| {
                            tbl.col_widths_twips
                                .get(ci)
                                .copied()
                                .filter(|&w| w >= 360)
                                .unwrap_or(col_w)
                        })
                        .collect();
                    let tbl_total_w: u32 = if !tbl.col_widths_twips.is_empty() {
                        col_widths.iter().sum::<u32>().max(720)
                    } else {
                        avail_twips
                    };
                    let tbl_jc = match tbl.align.trim().to_ascii_lowercase().as_str() {
                        "center" => r#"<w:jc w:val="center"/>"#,
                        "right" => r#"<w:jc w:val="right"/>"#,
                        _ => "",
                    };
                    let bdr_outer = if tbl.border_color.trim().is_empty() {
                        "999999".to_string()
                    } else {
                        xml_escape(tbl.border_color.trim().trim_start_matches('#'))
                    };
                    let bdr_inner = if tbl.border_color.trim().is_empty() {
                        "CCCCCC".to_string()
                    } else {
                        bdr_outer.clone()
                    };
                    let has_tbl_look = tbl.banded_rows
                        || tbl.banded_columns
                        || tbl.last_row
                        || tbl.first_column
                        || tbl.last_column;
                    let tbl_look = if has_tbl_look {
                        let first_row_bit = if tbl.header_row { 1 } else { 0 };
                        let last_row_bit = if tbl.last_row { 1 } else { 0 };
                        let first_col_bit = if tbl.first_column { 1 } else { 0 };
                        let last_col_bit = if tbl.last_column { 1 } else { 0 };
                        let no_hband_bit = if tbl.banded_rows { 0 } else { 1 };
                        let no_vband_bit = if tbl.banded_columns { 0 } else { 1 };
                        let mask: u16 = (first_row_bit * 0x0020)
                            | (last_row_bit * 0x0040)
                            | (first_col_bit * 0x0080)
                            | (last_col_bit * 0x0100)
                            | (no_hband_bit * 0x0200)
                            | (no_vband_bit * 0x0400);
                        format!(
                            r#"<w:tblLook w:val="{mask:04X}" w:firstRow="{first_row_bit}" w:lastRow="{last_row_bit}" w:firstColumn="{first_col_bit}" w:lastColumn="{last_col_bit}" w:noHBand="{no_hband_bit}" w:noVBand="{no_vband_bit}"/>"#
                        )
                    } else {
                        String::new()
                    };
                    let (cm_tb, cm_lr) = if tbl.cell_margin_twips > 0 {
                        (tbl.cell_margin_twips, tbl.cell_margin_twips)
                    } else {
                        (80u32, 108u32)
                    };
                    let tbl_cap_xml = if !tbl.caption.trim().is_empty() {
                        format!(
                            r#"<w:tblCaption w:val="{}"/>"#,
                            xml_escape(tbl.caption.trim())
                        )
                    } else {
                        String::new()
                    };
                    let tbl_desc_xml = if !tbl.description.trim().is_empty() {
                        format!(
                            r#"<w:tblDescription w:val="{}"/>"#,
                            xml_escape(tbl.description.trim())
                        )
                    } else {
                        String::new()
                    };
                    let tbl_cs_xml = if tbl.cell_spacing_twips > 0 {
                        format!(
                            r#"<w:tblCellSpacing w:w="{}" w:type="dxa"/>"#,
                            tbl.cell_spacing_twips
                        )
                    } else {
                        String::new()
                    };
                    let tbl_layout_xml = if tbl.layout_fixed {
                        r#"<w:tblLayout w:type="fixed"/>"#
                    } else {
                        ""
                    };
                    let tbl_float_xml = if tbl.wrap_around_text {
                        let xspec = match tbl.float_h_align.trim() {
                            "center" | "right" | "inside" | "outside" => tbl.float_h_align.trim(),
                            _ => "left",
                        };
                        let py = if tbl.float_v_offset_twips != 0 {
                            tbl.float_v_offset_twips
                        } else {
                            1
                        };
                        format!(
                            r#"<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:horzAnchor="margin" w:tblpXSpec="{xspec}" w:tblpY="{py}"/><w:tblOverlap w:val="never"/>"#
                        )
                    } else {
                        String::new()
                    };
                    let tbl_bidi_xml = if tbl.bidi_visual {
                        "<w:bidiVisual/>"
                    } else {
                        ""
                    };
                    let tbl_style_ref_xml = match table_style_id_for_table(tbl) {
                        Some(sid) => format!(r#"<w:tblStyle w:val="{sid}"/>"#),
                        None => String::new(),
                    };
                    let tbl_rband_xml = if tbl.style_row_band_size >= 1 {
                        format!(
                            r#"<w:tblStyleRowBandSize w:val="{}"/>"#,
                            tbl.style_row_band_size
                        )
                    } else {
                        String::new()
                    };
                    let tbl_cband_xml = if tbl.style_col_band_size >= 1 {
                        format!(
                            r#"<w:tblStyleColBandSize w:val="{}"/>"#,
                            tbl.style_col_band_size
                        )
                    } else {
                        String::new()
                    };
                    let tbl_ind_xml = if tbl.indent_twips != 0 {
                        format!(r#"<w:tblInd w:w="{}" w:type="dxa"/>"#, tbl.indent_twips)
                    } else {
                        String::new()
                    };
                    let tbl_pr_change_xml = if !tbl.tbl_pr_change_author.trim().is_empty() {
                        let tc_id = rev_id_seq;
                        rev_id_seq += 1;
                        let tc_date = if tbl.tbl_pr_change_date.trim().is_empty() {
                            "2026-12-06T00:00:00Z"
                        } else {
                            tbl.tbl_pr_change_date.trim()
                        };
                        format!(
                            r#"<w:tblPrChange w:id="{tc_id}" w:author="{}" w:date="{}"><w:tblPr><w:tblW w:w="{tbl_total_w}" w:type="dxa"/></w:tblPr></w:tblPrChange>"#,
                            xml_escape(tbl.tbl_pr_change_author.trim()),
                            xml_escape(tc_date)
                        )
                    } else {
                        String::new()
                    };
                    body.push_str(&format!(
                        r#"<w:tbl><w:tblPr>{tbl_style_ref_xml}{tbl_float_xml}{tbl_bidi_xml}{tbl_rband_xml}{tbl_cband_xml}<w:tblW w:w="{tbl_total_w}" w:type="dxa"/>{tbl_jc}{tbl_cs_xml}{tbl_ind_xml}<w:tblBorders><w:top w:val="single" w:sz="4" w:color="{bdr_outer}"/><w:left w:val="single" w:sz="4" w:color="{bdr_outer}"/><w:bottom w:val="single" w:sz="4" w:color="{bdr_outer}"/><w:right w:val="single" w:sz="4" w:color="{bdr_outer}"/><w:insideH w:val="single" w:sz="4" w:color="{bdr_inner}"/><w:insideV w:val="single" w:sz="4" w:color="{bdr_inner}"/></w:tblBorders>{tbl_layout_xml}<w:tblCellMar><w:top w:w="{cm_tb}" w:type="dxa"/><w:left w:w="{cm_lr}" w:type="dxa"/><w:bottom w:w="{cm_tb}" w:type="dxa"/><w:right w:w="{cm_lr}" w:type="dxa"/></w:tblCellMar>{tbl_look}{tbl_cap_xml}{tbl_desc_xml}{tbl_pr_change_xml}</w:tblPr><w:tblGrid>"#
                    ));
                    for cw in &col_widths {
                        body.push_str(&format!(r#"<w:gridCol w:w="{cw}"/>"#));
                    }
                    if !tbl.tbl_grid_change_widths_twips.is_empty() {
                        let tgc_id = rev_id_seq;
                        rev_id_seq += 1;
                        body.push_str(&format!(r#"<w:tblGridChange w:id="{tgc_id}"><w:tblGrid>"#));
                        for old_w in &tbl.tbl_grid_change_widths_twips {
                            if *old_w > 0 {
                                body.push_str(&format!(r#"<w:gridCol w:w="{old_w}"/>"#));
                            }
                        }
                        body.push_str("</w:tblGrid></w:tblGridChange>");
                    }
                    body.push_str("</w:tblGrid>");
                    for (r_idx, row) in tbl.rows.iter().enumerate() {
                        body.push_str("<w:tr>");
                        let need_hdr = r_idx == 0 && tbl.header_row;
                        let need_rh = tbl.row_height_twips > 0;
                        let need_cs = tbl.cant_split_rows;
                        let need_hidden = tbl.hidden_rows.contains(&r_idx);
                        let row_cnf = tbl
                            .row_cnf_styles
                            .get(r_idx)
                            .map(|s| s.trim())
                            .filter(|s| !s.is_empty());
                        let row_revs: Vec<&WordTableRowRevision> = tbl
                            .row_revisions
                            .iter()
                            .filter(|rr| rr.row_index == r_idx)
                            .collect();
                        if need_hdr
                            || need_rh
                            || need_cs
                            || need_hidden
                            || row_cnf.is_some()
                            || !row_revs.is_empty()
                        {
                            body.push_str("<w:trPr>");
                            if let Some(rcnf) = row_cnf {
                                body.push_str(&format!(
                                    r#"<w:cnfStyle w:val="{}"/>"#,
                                    xml_escape(rcnf)
                                ));
                            }
                            if need_cs {
                                body.push_str("<w:cantSplit/>");
                            }
                            if need_hdr {
                                body.push_str("<w:tblHeader/>");
                            }
                            if need_rh {
                                body.push_str(&format!(
                                    r#"<w:trHeight w:val="{}" w:hRule="atLeast"/>"#,
                                    tbl.row_height_twips
                                ));
                            }
                            if need_hidden {
                                body.push_str("<w:hidden/>");
                            }
                            for rr in &row_revs {
                                let rrid = rev_id_seq;
                                rev_id_seq += 1;
                                let r_auth = if rr.author.trim().is_empty() {
                                    "HMS Reviewer"
                                } else {
                                    rr.author.trim()
                                };
                                let r_date = if rr.date.trim().is_empty() {
                                    "2026-12-06T00:00:00Z"
                                } else {
                                    rr.date.trim()
                                };
                                match rr.kind.trim() {
                                    "ins" => {
                                        body.push_str(&format!(
                                            r#"<w:ins w:id="{rrid}" w:author="{}" w:date="{}"/>"#,
                                            xml_escape(r_auth),
                                            xml_escape(r_date)
                                        ));
                                    }
                                    "del" => {
                                        body.push_str(&format!(
                                            r#"<w:del w:id="{rrid}" w:author="{}" w:date="{}"/>"#,
                                            xml_escape(r_auth),
                                            xml_escape(r_date)
                                        ));
                                    }
                                    "trPrChange" => {
                                        body.push_str(&format!(
                                            r#"<w:trPrChange w:id="{rrid}" w:author="{}" w:date="{}"><w:trPr/></w:trPrChange>"#,
                                            xml_escape(r_auth),
                                            xml_escape(r_date)
                                        ));
                                    }
                                    _ => {}
                                }
                            }
                            body.push_str("</w:trPr>");
                        }
                        let mut grid_col = 0usize;
                        for cell in row {
                            let span = cell.col_span.max(1);
                            let cell_w: u32 = (grid_col..(grid_col + span as usize))
                                .map(|ci| col_widths.get(ci).copied().unwrap_or(col_w))
                                .sum();
                            grid_col += span as usize;
                            body.push_str("<w:tc><w:tcPr>");
                            let ccnf = cell.cnf_style.trim();
                            if !ccnf.is_empty() {
                                body.push_str(&format!(
                                    r#"<w:cnfStyle w:val="{}"/>"#,
                                    xml_escape(ccnf)
                                ));
                            }
                            body.push_str(&format!(r#"<w:tcW w:w="{cell_w}" w:type="dxa"/>"#));
                            if span > 1 {
                                body.push_str(&format!(r#"<w:gridSpan w:val="{span}"/>"#));
                            }
                            match cell.v_merge.trim() {
                                "restart" => body.push_str(r#"<w:vMerge w:val="restart"/>"#),
                                "continue" => body.push_str("<w:vMerge/>"),
                                _ => {}
                            }
                            let cdiag = cell.diagonal_border.trim();
                            if matches!(cdiag, "tl2br" | "tr2bl") {
                                let diag_hex = if tbl.border_color.trim().is_empty() {
                                    "CBD5E1"
                                } else {
                                    tbl.border_color.trim().trim_start_matches('#')
                                };
                                body.push_str(&format!(
                                    r#"<w:tcBorders><w:{cdiag} w:val="single" w:sz="6" w:space="0" w:color="{}"/></w:tcBorders>"#,
                                    xml_escape(diag_hex)
                                ));
                            }
                            if !cell.shading.is_empty() {
                                let sh = cell.shading.trim_start_matches('#');
                                body.push_str(&format!(
                                    r#"<w:shd w:val="clear" w:color="auto" w:fill="{}"/>"#,
                                    xml_escape(sh)
                                ));
                            } else if tbl.banded_rows && r_idx > 0 && r_idx % 2 == 1 {
                                body.push_str(
                                    r#"<w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/>"#,
                                );
                            }
                            if cell.no_wrap {
                                body.push_str("<w:noWrap/>");
                            }
                            if cell.margin_top_twips > 0
                                || cell.margin_left_twips > 0
                                || cell.margin_bottom_twips > 0
                                || cell.margin_right_twips > 0
                            {
                                body.push_str("<w:tcMar>");
                                if cell.margin_top_twips > 0 {
                                    body.push_str(&format!(
                                        r#"<w:top w:w="{}" w:type="dxa"/>"#,
                                        cell.margin_top_twips
                                    ));
                                }
                                if cell.margin_left_twips > 0 {
                                    body.push_str(&format!(
                                        r#"<w:left w:w="{}" w:type="dxa"/>"#,
                                        cell.margin_left_twips
                                    ));
                                }
                                if cell.margin_bottom_twips > 0 {
                                    body.push_str(&format!(
                                        r#"<w:bottom w:w="{}" w:type="dxa"/>"#,
                                        cell.margin_bottom_twips
                                    ));
                                }
                                if cell.margin_right_twips > 0 {
                                    body.push_str(&format!(
                                        r#"<w:right w:w="{}" w:type="dxa"/>"#,
                                        cell.margin_right_twips
                                    ));
                                }
                                body.push_str("</w:tcMar>");
                            }
                            let ctd = cell.text_direction.trim();
                            if matches!(ctd, "tbRl" | "btLr" | "lrTb") {
                                body.push_str(&format!(r#"<w:textDirection w:val="{ctd}"/>"#));
                            }
                            if cell.fit_text {
                                body.push_str("<w:tcFitText/>");
                            }
                            let cva = cell.v_align.trim().to_ascii_lowercase();
                            if matches!(cva.as_str(), "top" | "center" | "bottom") {
                                body.push_str(&format!(r#"<w:vAlign w:val="{cva}"/>"#));
                            }
                            if cell.hide_mark {
                                body.push_str("<w:hideMark/>");
                            }
                            if !cell.tc_pr_change_author.trim().is_empty() {
                                let tcc_id = rev_id_seq;
                                rev_id_seq += 1;
                                let tcc_date = if cell.tc_pr_change_date.trim().is_empty() {
                                    "2026-12-06T00:00:00Z"
                                } else {
                                    cell.tc_pr_change_date.trim()
                                };
                                body.push_str(&format!(
                                    r#"<w:tcPrChange w:id="{tcc_id}" w:author="{}" w:date="{}"><w:tcPr><w:tcW w:w="{cell_w}" w:type="dxa"/></w:tcPr></w:tcPrChange>"#,
                                    xml_escape(cell.tc_pr_change_author.trim()),
                                    xml_escape(tcc_date)
                                ));
                            }
                            body.push_str("</w:tcPr>");
                            let calign = cell.align.trim();
                            let ppr = if !calign.is_empty() && calign != "left" {
                                format!(r#"<w:pPr><w:jc w:val="{}"/></w:pPr>"#, xml_escape(calign))
                            } else {
                                String::new()
                            };
                            let mut rpr = String::new();
                            if !cell.font_family.is_empty() {
                                let ff = xml_escape(&cell.font_family);
                                rpr.push_str(&format!(
                                    r#"<w:rFonts w:ascii="{ff}" w:hAnsi="{ff}"/>"#
                                ));
                            }
                            if cell.bold {
                                rpr.push_str("<w:b/>");
                            }
                            if cell.italic {
                                rpr.push_str("<w:i/>");
                            }
                            if !cell.color.is_empty() {
                                let hex = cell.color.trim_start_matches('#');
                                rpr.push_str(&format!(r#"<w:color w:val="{}"/>"#, xml_escape(hex)));
                            }
                            if cell.font_size_pt > 0.0 {
                                let half = (cell.font_size_pt * 2.0).round() as u32;
                                rpr.push_str(&format!(r#"<w:sz w:val="{half}"/>"#));
                            }
                            if !rpr.is_empty() {
                                rpr = format!("<w:rPr>{rpr}</w:rPr>");
                            }
                            for line in cell.text.split('\n') {
                                body.push_str(&format!(
                                    r#"<w:p>{ppr}<w:r>{rpr}<w:t xml:space="preserve">{}</w:t></w:r></w:p>"#,
                                    xml_escape(line)
                                ));
                            }
                            body.push_str("</w:tc>");
                        }
                        body.push_str("</w:tr>");
                    }
                    body.push_str("</w:tbl>");
                }
            }
        }

        let ps = &doc.page_setup;
        let orient_attr = if ps.landscape {
            r#" w:orient="landscape""#
        } else {
            ""
        };
        body.push_str("<w:sectPr>");
        body.push_str(&hf_refs);
        if !fn_pr_inner.is_empty() {
            body.push_str(&format!("<w:footnotePr>{fn_pr_inner}</w:footnotePr>"));
        }
        if !en_pr_inner.is_empty() {
            body.push_str(&format!("<w:endnotePr>{en_pr_inner}</w:endnotePr>"));
        }
        let sec_type = ps.section_start_type.trim();
        if matches!(sec_type, "nextPage" | "continuous" | "evenPage" | "oddPage") {
            body.push_str(&format!(r#"<w:type w:val="{sec_type}"/>"#));
        }
        let hdr_dist = if ps.header_dist_twips > 0 {
            ps.header_dist_twips
        } else {
            720
        };
        let ftr_dist = if ps.footer_dist_twips > 0 {
            ps.footer_dist_twips
        } else {
            720
        };
        let gutter_attr = if ps.gutter_twips > 0 {
            format!(r#" w:gutter="{}""#, ps.gutter_twips)
        } else {
            String::new()
        };
        body.push_str(&format!(
            r#"<w:pgSz w:w="{}" w:h="{}"{orient_attr}/><w:pgMar w:top="{}" w:right="{}" w:bottom="{}" w:left="{}" w:header="{hdr_dist}" w:footer="{ftr_dist}"{gutter_attr}/>"#,
            ps.width_twips, ps.height_twips, ps.margin_top_twips, ps.margin_right_twips, ps.margin_bottom_twips, ps.margin_left_twips
        ));
        if ps.paper_src_first_tray > 0 || ps.paper_src_other_tray > 0 {
            let mut psrc = String::new();
            if ps.paper_src_first_tray > 0 {
                psrc.push_str(&format!(r#" w:first="{}""#, ps.paper_src_first_tray));
            }
            if ps.paper_src_other_tray > 0 {
                psrc.push_str(&format!(r#" w:other="{}""#, ps.paper_src_other_tray));
            }
            body.push_str(&format!("<w:paperSrc{psrc}/>"));
        }
        if !ps.page_border_color.trim().is_empty() {
            let bhex = xml_escape(ps.page_border_color.trim().trim_start_matches('#'));
            let bsz = if ps.page_border_sz > 0 {
                ps.page_border_sz
            } else {
                12
            };
            let off_val = match ps.page_border_offset_from.trim() {
                "text" => "text",
                _ => "page",
            };
            let z_attr = match ps.page_border_z_order.trim() {
                "front" => r#" w:zOrder="front""#,
                "back" => r#" w:zOrder="back""#,
                _ => "",
            };
            let disp_attr = match ps.page_border_display.trim() {
                "allPages" => r#" w:display="allPages""#,
                "firstPage" => r#" w:display="firstPage""#,
                "notFirstPage" => r#" w:display="notFirstPage""#,
                _ => "",
            };
            let bstyle = match ps.page_border_style.trim() {
                "double" | "triple" | "dashed" | "dotted" | "dotDash" | "wave" | "threeDEmboss"
                | "threeDEngrave" => ps.page_border_style.trim(),
                _ => "single",
            };
            let sp_t = if ps.page_border_space_top > 0 {
                ps.page_border_space_top.min(31)
            } else {
                24
            };
            let sp_l = if ps.page_border_space_left > 0 {
                ps.page_border_space_left.min(31)
            } else {
                24
            };
            let sp_b = if ps.page_border_space_bottom > 0 {
                ps.page_border_space_bottom.min(31)
            } else {
                24
            };
            let sp_r = if ps.page_border_space_right > 0 {
                ps.page_border_space_right.min(31)
            } else {
                24
            };
            let shd_attr = if ps.page_border_shadow {
                r#" w:shadow="1""#
            } else {
                ""
            };
            let frm_attr = if ps.page_border_frame {
                r#" w:frame="1""#
            } else {
                ""
            };
            body.push_str(&format!(
                r#"<w:pgBorders w:offsetFrom="{off_val}"{z_attr}{disp_attr}><w:top w:val="{bstyle}" w:sz="{bsz}" w:space="{sp_t}" w:color="{bhex}"{shd_attr}{frm_attr}/><w:left w:val="{bstyle}" w:sz="{bsz}" w:space="{sp_l}" w:color="{bhex}"{shd_attr}{frm_attr}/><w:bottom w:val="{bstyle}" w:sz="{bsz}" w:space="{sp_b}" w:color="{bhex}"{shd_attr}{frm_attr}/><w:right w:val="{bstyle}" w:sz="{bsz}" w:space="{sp_r}" w:color="{bhex}"{shd_attr}{frm_attr}/></w:pgBorders>"#
            ));
        }
        if ps.line_numbering {
            let cb = ps.line_num_count_by.max(1);
            let rst = match ps.line_num_restart.trim() {
                "continuous" => "continuous",
                "newSection" => "newSection",
                _ => "newPage",
            };
            let start_attr = if ps.line_num_start > 1 {
                format!(r#" w:start="{}""#, ps.line_num_start - 1)
            } else {
                String::new()
            };
            let dist_attr = if ps.line_num_distance_twips > 0 {
                format!(r#" w:distance="{}""#, ps.line_num_distance_twips)
            } else {
                String::new()
            };
            body.push_str(&format!(
                r#"<w:lnNumType w:countBy="{cb}"{start_attr}{dist_attr} w:restart="{rst}"/>"#
            ));
        }
        let pg_fmt = normalize_footnote_num_fmt(&ps.page_number_fmt);
        let pg_chap_sep = match ps.page_number_chap_sep.trim() {
            "hyphen" | "period" | "colon" | "emDash" | "enDash" => ps.page_number_chap_sep.trim(),
            _ => "",
        };
        if ps.page_number_start > 0
            || !pg_fmt.is_empty()
            || (1..=9).contains(&ps.page_number_chap_style)
            || !pg_chap_sep.is_empty()
        {
            body.push_str("<w:pgNumType");
            if !pg_fmt.is_empty() {
                body.push_str(&format!(r#" w:fmt="{pg_fmt}""#));
            }
            if ps.page_number_start > 0 {
                body.push_str(&format!(r#" w:start="{}""#, ps.page_number_start));
            }
            if (1..=9).contains(&ps.page_number_chap_style) {
                body.push_str(&format!(r#" w:chapStyle="{}""#, ps.page_number_chap_style));
            }
            if !pg_chap_sep.is_empty() {
                body.push_str(&format!(r#" w:chapSep="{pg_chap_sep}""#));
            }
            body.push_str("/>");
        }
        if ps.columns > 1 {
            let sep_attr = if ps.column_line_between {
                r#" w:sep="1""#
            } else {
                ""
            };
            let col_space = if ps.column_space_twips > 0 {
                ps.column_space_twips
            } else {
                720
            };
            if ps.column_widths_twips.len() >= 2 {
                let n = ps.column_widths_twips.len();
                body.push_str(&format!(
                    r#"<w:cols w:num="{n}"{sep_attr} w:space="{col_space}" w:equalWidth="0">"#
                ));
                for &cw in &ps.column_widths_twips {
                    body.push_str(&format!(
                        r#"<w:col w:w="{}" w:space="{col_space}"/>"#,
                        cw.max(720)
                    ));
                }
                body.push_str("</w:cols>");
            } else {
                body.push_str(&format!(
                    r#"<w:cols w:num="{}"{sep_attr} w:space="{col_space}"/>"#,
                    ps.columns
                ));
            }
        }
        if ps.section_form_prot {
            body.push_str("<w:formProt/>");
        }
        let sv = ps.vertical_align.trim().to_ascii_lowercase();
        if matches!(sv.as_str(), "top" | "center" | "both" | "bottom") {
            body.push_str(&format!(r#"<w:vAlign w:val="{sv}"/>"#));
        }
        if ps.suppress_endnotes {
            body.push_str("<w:noEndnote/>");
        }
        if doc.different_first_page {
            body.push_str("<w:titlePg/>");
        }
        if ps.section_bidi {
            body.push_str("<w:bidi/>");
        }
        if ps.rtl_gutter {
            body.push_str("<w:rtlGutter/>");
        }
        let dg_type = match ps.doc_grid_type.trim() {
            "default" => "default",
            "lines" => "lines",
            "linesAndChars" => "linesAndChars",
            "snapToChars" => "snapToChars",
            _ => "",
        };
        if !dg_type.is_empty() || ps.doc_grid_line_pitch > 0 || ps.doc_grid_char_space != 0 {
            let mut dg_attrs = String::new();
            if !dg_type.is_empty() {
                dg_attrs.push_str(&format!(r#" w:type="{dg_type}""#));
            }
            if ps.doc_grid_line_pitch > 0 {
                dg_attrs.push_str(&format!(r#" w:linePitch="{}""#, ps.doc_grid_line_pitch));
            }
            if ps.doc_grid_char_space != 0 {
                dg_attrs.push_str(&format!(r#" w:charSpace="{}""#, ps.doc_grid_char_space));
            }
            body.push_str(&format!("<w:docGrid{dg_attrs}/>"));
        }
        if !ps.sect_pr_change_author.trim().is_empty() {
            let sc_id = rev_id_seq;
            let sc_date = if ps.sect_pr_change_date.trim().is_empty() {
                "2026-12-06T00:00:00Z"
            } else {
                ps.sect_pr_change_date.trim()
            };
            body.push_str(&format!(
                r#"<w:sectPrChange w:id="{sc_id}" w:author="{}" w:date="{}"><w:sectPr><w:pgMar w:top="{}" w:right="{}" w:bottom="{}" w:left="{}" w:header="{hdr_dist}" w:footer="{ftr_dist}"/></w:sectPr></w:sectPrChange>"#,
                xml_escape(ps.sect_pr_change_author.trim()),
                xml_escape(sc_date),
                ps.margin_top_twips, ps.margin_right_twips, ps.margin_bottom_twips, ps.margin_left_twips
            ));
        }
        body.push_str("</w:sectPr></w:body></w:document>");

        zip.start_file("word/document.xml", opts)
            .map_err(|e| e.to_string())?;
        zip.write_all(body.as_bytes()).map_err(|e| e.to_string())?;
        zip.finish().map_err(|e| e.to_string())?;
    }
    Ok(buf)
}

fn rtf_push_escaped(out: &mut String, text: &str) {
    for ch in text.chars() {
        match ch {
            '\\' => out.push_str("\\\\"),
            '{' => out.push_str("\\{"),
            '}' => out.push_str("\\}"),
            '\n' => out.push_str("\\line "),
            c if (c as u32) < 128 => out.push(c),
            c => {
                let code = c as u32;
                let signed = if code > 32767 {
                    (code as i32) - 65536
                } else {
                    code as i32
                };
                out.push_str(&format!("\\u{signed}?"));
            }
        }
    }
}

pub fn doc_to_rtf(doc: &WordDocumentModel) -> String {
    let mut out = String::from("{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Calibri;}}\n");
    for blk in &doc.blocks {
        match blk {
            WordBlock::Paragraph(p) => {
                match p.align.as_str() {
                    "center" => out.push_str("\\qc "),
                    "right" => out.push_str("\\qr "),
                    "both" | "justify" => out.push_str("\\qj "),
                    _ => out.push_str("\\ql "),
                }
                for run in &p.runs {
                    if run.bold {
                        out.push_str("\\b ");
                    }
                    if run.italic {
                        out.push_str("\\i ");
                    }
                    if run.underline {
                        out.push_str("\\ul ");
                    }
                    if run.font_size_pt > 0.0 {
                        out.push_str(&format!("\\fs{} ", (run.font_size_pt * 2.0).round() as u32));
                    }
                    rtf_push_escaped(&mut out, &run.text);
                    if run.bold {
                        out.push_str("\\b0 ");
                    }
                    if run.italic {
                        out.push_str("\\i0 ");
                    }
                    if run.underline {
                        out.push_str("\\ulnone ");
                    }
                }
                out.push_str("\\par\n");
            }
            WordBlock::Table(tbl) => {
                let ncols = tbl.rows.iter().map(|r| r.len()).max().unwrap_or(1).max(1);
                let col_w = (9000 / ncols).max(1200);
                for row in &tbl.rows {
                    out.push_str("\\trowd\\trgaph108");
                    for ci in 0..ncols {
                        out.push_str(&format!("\\cellx{}", (ci + 1) * col_w));
                    }
                    out.push('\n');
                    for ci in 0..ncols {
                        out.push_str("\\intbl ");
                        if let Some(cell) = row.get(ci) {
                            if cell.bold {
                                out.push_str("\\b ");
                            }
                            rtf_push_escaped(&mut out, &cell.text);
                            if cell.bold {
                                out.push_str("\\b0 ");
                            }
                        }
                        out.push_str("\\cell ");
                    }
                    out.push_str("\\row\n");
                }
            }
        }
    }
    out.push('}');
    out
}

pub fn rtf_to_doc(rtf: &str) -> WordDocumentModel {
    let mut doc = WordDocumentModel::default();
    let mut cur_p = WordParagraph::default();
    let mut cur_text = String::new();
    let mut bold = false;
    let mut italic = false;
    let mut underline = false;
    let mut skip_group = 0usize;
    let bytes = rtf.as_bytes();
    let mut i = 0usize;

    let flush_run = |txt: &mut String, p: &mut WordParagraph, b: bool, it: bool, ul: bool| {
        if !txt.is_empty() {
            p.runs.push(WordRun {
                text: std::mem::take(txt),
                bold: b,
                italic: it,
                underline: ul,
                ..Default::default()
            });
        }
    };

    while i < bytes.len() {
        let ch = bytes[i] as char;
        if ch == '{' {
            if skip_group > 0
                || rtf[i..].starts_with("{\\fonttbl")
                || rtf[i..].starts_with("{\\colortbl")
                || rtf[i..].starts_with("{\\stylesheet")
                || rtf[i..].starts_with("{\\*")
            {
                skip_group += 1;
            }
            i += 1;
        } else if ch == '}' {
            skip_group = skip_group.saturating_sub(1);
            i += 1;
        } else if skip_group > 0 {
            i += 1;
        } else if ch == '\\' && i + 1 < bytes.len() {
            i += 1;
            let next = bytes[i] as char;
            if matches!(next, '\\' | '{' | '}') {
                cur_text.push(next);
                i += 1;
            } else if next == '\'' && i + 2 < bytes.len() {
                if let Ok(byte_val) = u8::from_str_radix(&rtf[i + 1..i + 3], 16) {
                    cur_text.push(byte_val as char);
                }
                i += 3;
            } else {
                let start = i;
                while i < bytes.len() && (bytes[i] as char).is_ascii_alphabetic() {
                    i += 1;
                }
                let word = &rtf[start..i];
                let mut param = String::new();
                if i < bytes.len() && (bytes[i] == b'-' || (bytes[i] as char).is_ascii_digit()) {
                    let ps = i;
                    i += 1;
                    while i < bytes.len() && (bytes[i] as char).is_ascii_digit() {
                        i += 1;
                    }
                    param = rtf[ps..i].to_string();
                }
                if i < bytes.len() && bytes[i] == b' ' {
                    i += 1;
                }
                match word {
                    "b" => {
                        flush_run(&mut cur_text, &mut cur_p, bold, italic, underline);
                        bold = param != "0";
                    }
                    "i" => {
                        flush_run(&mut cur_text, &mut cur_p, bold, italic, underline);
                        italic = param != "0";
                    }
                    "ul" => {
                        flush_run(&mut cur_text, &mut cur_p, bold, italic, underline);
                        underline = param != "0";
                    }
                    "ulnone" => {
                        flush_run(&mut cur_text, &mut cur_p, bold, italic, underline);
                        underline = false;
                    }
                    "par" => {
                        flush_run(&mut cur_text, &mut cur_p, bold, italic, underline);
                        doc.blocks
                            .push(WordBlock::Paragraph(std::mem::take(&mut cur_p)));
                    }
                    "line" => cur_text.push('\n'),
                    "u" => {
                        if let Ok(num) = param.parse::<i32>() {
                            let code = if num < 0 {
                                (num + 65536) as u32
                            } else {
                                num as u32
                            };
                            if let Some(uc) = char::from_u32(code) {
                                cur_text.push(uc);
                            }
                            if i < bytes.len() && bytes[i] == b'?' {
                                i += 1;
                            }
                        }
                    }
                    _ => {}
                }
            }
        } else if ch == '\r' || ch == '\n' {
            i += 1;
        } else {
            let ch_len = ch.len_utf8();
            cur_text.push(ch);
            i += ch_len;
        }
    }
    flush_run(&mut cur_text, &mut cur_p, bold, italic, underline);
    if !cur_p.runs.is_empty() || doc.blocks.is_empty() {
        doc.blocks.push(WordBlock::Paragraph(cur_p));
    }
    doc
}

pub fn extract_legacy_doc(path: &Path) -> Result<WordDocumentModel, String> {
    let f = File::open(path).map_err(|e| format!("Cannot open .doc: {e}"))?;
    let mut comp = cfb::CompoundFile::open(f).map_err(|e| format!("Invalid CFB .doc: {e}"))?;
    let mut word_doc = Vec::new();
    {
        let mut stream = comp
            .open_stream("WordDocument")
            .or_else(|_| comp.open_stream("/WordDocument"))
            .map_err(|e| format!("Missing WordDocument stream: {e}"))?;
        stream
            .read_to_end(&mut word_doc)
            .map_err(|e| e.to_string())?;
    }
    // Extract readable Unicode/ASCII text runs from WordDocument stream cleanly
    let mut text = String::new();
    let mut buf_run = String::new();
    for &chunk in word_doc.as_chunks::<2>().0 {
        let code = u16::from_le_bytes(chunk);
        if (0x0020..=0x007E).contains(&code)
            || (0x00A0..=0x024F).contains(&code)
            || (0x1E00..=0x1EFF).contains(&code)
            || code == 0x000D
        {
            if code == 0x000D {
                buf_run.push('\n');
            } else if let Some(ch) = char::from_u32(code as u32) {
                buf_run.push(ch);
            }
        } else {
            if buf_run.chars().filter(|c| c.is_alphanumeric()).count() >= 4 {
                text.push_str(&buf_run);
                text.push('\n');
            }
            buf_run.clear();
        }
    }
    if buf_run.chars().filter(|c| c.is_alphanumeric()).count() >= 4 {
        text.push_str(&buf_run);
    }
    let mut doc = WordDocumentModel::default();
    for line in text.lines() {
        let t = line.trim();
        if !t.is_empty() {
            doc.blocks.push(WordBlock::Paragraph(WordParagraph {
                runs: vec![WordRun {
                    text: t.to_string(),
                    ..Default::default()
                }],
                ..Default::default()
            }));
        }
    }
    if doc.blocks.is_empty() {
        doc.blocks
            .push(WordBlock::Paragraph(WordParagraph::default()));
    }
    Ok(doc)
}

pub fn read_docx_file(path: &Path) -> Result<WordDocumentModel, String> {
    let bytes = fs::read(path).map_err(|e| format!("Read failed: {e}"))?;
    read_docx_bytes(&bytes)
}

pub fn write_docx_file(
    doc: &WordDocumentModel,
    path: &Path,
    is_template: bool,
) -> Result<(), String> {
    let bytes = write_docx_bytes(doc, is_template)?;
    if let Some(parent) = path.parent() {
        fs::create_dir_all(parent).map_err(|e| e.to_string())?;
    }
    fs::write(path, bytes).map_err(|e| format!("Write failed: {e}"))
}

/// The font and the size (in half points) that most of the body text has. `None` if some text
/// relies on the default format, which must then stay as it is.
fn main_font(doc: &WordDocumentModel) -> Option<(String, u32)> {
    let mut length: BTreeMap<(String, u32), usize> = BTreeMap::new();
    for block in &doc.blocks {
        let WordBlock::Paragraph(p) = block else {
            continue;
        };
        for run in p.runs.iter().filter(|r| !r.text.is_empty()) {
            if run.font_family.is_empty() || run.font_size_pt <= 0.0 {
                return None;
            }
            let format = (
                run.font_family.clone(),
                (run.font_size_pt * 2.0).round() as u32,
            );
            *length.entry(format).or_default() += run.text.chars().count();
        }
    }
    length
        .into_iter()
        .max_by_key(|(_, n)| *n)
        .map(|(format, _)| format)
}

const DEFAULT_STYLES_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault><w:pPrDefault><w:pPr/></w:pPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:rPr><w:b/><w:sz w:val="48"/><w:color w:val="185ABD"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:rPr><w:i/><w:sz w:val="28"/><w:color w:val="595959"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/><w:color w:val="185ABD"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="26"/><w:color w:val="185ABD"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/><w:color w:val="1F4E79"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:rPr><w:i/><w:color w:val="404040"/></w:rPr></w:style>
  <w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style>
  <w:style w:type="character" w:styleId="Emphasis"><w:name w:val="Emphasis"/><w:rPr><w:i/></w:rPr></w:style>
  <w:style w:type="character" w:styleId="HMSAccentChar"><w:name w:val="HMS Accent Char"/><w:rPr><w:b/><w:color w:val="185ABD"/></w:rPr></w:style>
</w:styles>"#;

fn parse_seq_caption_kind(instr: &str) -> String {
    let tokens: Vec<&str> = instr.split_whitespace().collect();
    for i in 0..tokens.len() {
        if tokens[i].eq_ignore_ascii_case("SEQ") {
            if let Some(kind) = tokens.get(i + 1) {
                let clean = kind.trim_matches('"');
                if clean.eq_ignore_ascii_case("Figure") {
                    return "Figure".to_string();
                }
                if clean.eq_ignore_ascii_case("Table") {
                    return "Table".to_string();
                }
                if clean.eq_ignore_ascii_case("Equation") {
                    return "Equation".to_string();
                }
                if !clean.is_empty() && !clean.starts_with('\\') {
                    return clean.to_string();
                }
            }
        }
    }
    String::new()
}

fn parse_pageref_field_target(instr: &str) -> Option<String> {
    let tokens: Vec<&str> = instr.split_whitespace().collect();
    for i in 0..tokens.len() {
        if tokens[i].eq_ignore_ascii_case("PAGEREF") {
            if let Some(tgt) = tokens.get(i + 1) {
                let clean = tgt.trim_matches('"');
                if !clean.is_empty() && !clean.starts_with('\\') {
                    return Some(clean.to_string());
                }
            }
        }
    }
    None
}

fn parse_ref_field_target(instr: &str) -> Option<String> {
    let tokens: Vec<&str> = instr.split_whitespace().collect();
    for i in 0..tokens.len() {
        if tokens[i].eq_ignore_ascii_case("REF") {
            if let Some(tgt) = tokens.get(i + 1) {
                let clean = tgt.trim_matches('"');
                if !clean.is_empty() && !clean.starts_with('\\') {
                    return Some(clean.to_string());
                }
            }
        }
    }
    None
}

fn parse_hyperlink_field_anchor(instr: &str) -> Option<String> {
    let tokens: Vec<&str> = instr.split_whitespace().collect();
    if !tokens.iter().any(|t| t.eq_ignore_ascii_case("HYPERLINK")) {
        return None;
    }
    for i in 0..tokens.len() {
        if tokens[i].eq_ignore_ascii_case("\\l") {
            if let Some(anc) = tokens.get(i + 1) {
                let clean = anc.trim_matches('"');
                if !clean.is_empty() {
                    return Some(clean.to_string());
                }
            }
        }
    }
    None
}

fn split_caption_number(text: &str, fallback_seq: u32) -> Option<(String, String, String)> {
    let bytes = text.as_bytes();
    let mut start = None;
    let mut end = 0usize;
    for (idx, &b) in bytes.iter().enumerate() {
        if b.is_ascii_digit() {
            if start.is_none() {
                start = Some(idx);
            }
            end = idx + 1;
        } else if start.is_some() {
            break;
        }
    }
    if let Some(s) = start {
        return Some((
            text[..s].to_string(),
            text[s..end].to_string(),
            text[end..].to_string(),
        ));
    }
    if !text.is_empty() {
        return Some((
            format!("{} ", text.trim_end()),
            fallback_seq.to_string(),
            String::new(),
        ));
    }
    None
}

const DEFAULT_NUMBERING_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>
    <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="◦"/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl>
    <w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="▪"/><w:pPr><w:ind w:left="2160" w:hanging="360"/></w:pPr></w:lvl>
    <w:lvl w:ilvl="3"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="–"/><w:pPr><w:ind w:left="2880" w:hanging="360"/></w:pPr></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>
    <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2."/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl>
    <w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="lowerRoman"/><w:lvlText w:val="%3."/><w:pPr><w:ind w:left="2160" w:hanging="360"/></w:pPr></w:lvl>
    <w:lvl w:ilvl="3"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="(%4)"/><w:pPr><w:ind w:left="2880" w:hanging="360"/></w:pPr></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>"#;

const DEFAULT_FONT_TABLE_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:font w:name="Calibri"><w:panose1 w:val="020F0502020204030204"/><w:charset w:val="00"/><w:family w:val="swiss"/><w:pitch w:val="variable"/><w:sig w:usb0="E0002EFF" w:usb1="C000247B" w:usb2="00000009" w:usb3="00000000" w:csb0="000001FF" w:csb1="00000000"/></w:font>
  <w:font w:name="Segoe UI"><w:panose1 w:val="020B0502040204020203"/><w:charset w:val="00"/><w:family w:val="swiss"/><w:pitch w:val="variable"/><w:sig w:usb0="E4002EFF" w:usb1="C000785B" w:usb2="00000009" w:usb3="00000000" w:csb0="000001FF" w:csb1="00000000"/></w:font>
  <w:font w:name="Times New Roman"><w:panose1 w:val="02020603050405020304"/><w:charset w:val="00"/><w:family w:val="roman"/><w:pitch w:val="variable"/><w:sig w:usb0="E0002EFF" w:usb1="C000785B" w:usb2="00000009" w:usb3="00000000" w:csb0="000001FF" w:csb1="00000000"/></w:font>
  <w:font w:name="Arial"><w:panose1 w:val="020B0604020202020204"/><w:charset w:val="00"/><w:family w:val="swiss"/><w:pitch w:val="variable"/><w:sig w:usb0="E0002EFF" w:usb1="C000785B" w:usb2="00000009" w:usb3="00000000" w:csb0="000001FF" w:csb1="00000000"/></w:font>
  <w:font w:name="Cambria"><w:panose1 w:val="02040503050406030204"/><w:charset w:val="00"/><w:family w:val="roman"/><w:pitch w:val="variable"/><w:sig w:usb0="E00006FF" w:usb1="400004FF" w:usb2="00000000" w:usb3="00000000" w:csb0="0000019F" w:csb1="00000000"/></w:font>
  <w:font w:name="Consolas"><w:panose1 w:val="020B0609020204030204"/><w:charset w:val="00"/><w:family w:val="modern"/><w:pitch w:val="fixed"/><w:sig w:usb0="E00006FF" w:usb1="0000FCFF" w:usb2="00000001" w:usb3="00000000" w:csb0="0000019F" w:csb1="00000000"/></w:font>
</w:fonts>"#;

const DEFAULT_WEB_SETTINGS_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:webSettings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:optimizeForBrowser/>
  <w:allowPNG/>
</w:webSettings>"#;

const DEFAULT_WORD_THEME_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="44546A"/></a:dk2>
      <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
      <a:accent1><a:srgbClr val="185ABD"/></a:accent1>
      <a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
      <a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>
      <a:accent4><a:srgbClr val="FFC000"/></a:accent4>
      <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>
      <a:accent6><a:srgbClr val="70AD47"/></a:accent6>
      <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
      <a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Office">
      <a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>"#;

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn docx_roundtrip_preserves_styles_tables_comments_and_unicode() {
        let doc = WordDocumentModel {
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    style_id: "Heading1".into(),
                    align: "center".into(),
                    runs: vec![WordRun {
                        text: "Báo cáo HMS-EDOC".into(),
                        bold: true,
                        color: "#185ABD".into(),
                        font_size_pt: 16.0,
                        ..Default::default()
                    }],
                    ..Default::default()
                }),
                WordBlock::Table(WordTable {
                    rows: vec![vec![
                        WordTableCell {
                            text: "Hạng mục".into(),
                            bold: true,
                            shading: "#D9E1F2".into(),
                            ..Default::default()
                        },
                        WordTableCell {
                            text: "Số lượng".into(),
                            bold: true,
                            shading: "#D9E1F2".into(),
                            ..Default::default()
                        },
                    ]],
                    header_row: false,
                    ..Default::default()
                }),
            ],
            header_text: "Tiêu đề đầu trang".into(),
            footer_text: "Trang 1".into(),
            comments: vec![WordComment {
                id: 1,
                author: "Sáng".into(),
                date: "2026-12-03T11:50:00Z".into(),
                text: "Kiểm tra số liệu".into(),
                block_index: 0,
                ..Default::default()
            }],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let parsed = read_docx_bytes(&bytes).unwrap();
        assert_eq!(parsed.blocks.len(), 2);
        assert_eq!(parsed.header_text, "Tiêu đề đầu trang");
        assert_eq!(parsed.footer_text, "Trang 1");
        assert_eq!(parsed.comments.len(), 1);
        assert_eq!(parsed.comments[0].text, "Kiểm tra số liệu");
    }

    #[test]
    fn docx_roundtrip_preserves_hyperlinks_spacing_indent_bg_watermark_and_docprops() {
        let doc = WordDocumentModel {
            blocks: vec![WordBlock::Paragraph(WordParagraph {
                style_id: "Normal".into(),
                align: "both".into(),
                indent_twips: 720,
                line_spacing_pct: 150,
                runs: vec![
                    WordRun {
                        text: "Truy cập ".into(),
                        ..Default::default()
                    },
                    WordRun {
                        text: "HMS Portal".into(),
                        underline: true,
                        color: "#0563C1".into(),
                        hyperlink: "https://hms.pro.vn/docs".into(),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            })],
            page_color: "#FEFCE8".into(),
            watermark: "CONFIDENTIAL".into(),
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        assert!(archive.by_name("docProps/core.xml").is_ok());
        assert!(archive.by_name("docProps/app.xml").is_ok());
        assert!(archive.by_name("word/settings.xml").is_ok());
        assert!(archive.by_name("docProps/custom.xml").is_ok());

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(back.page_color.to_uppercase(), "#FEFCE8");
        assert_eq!(back.watermark, "CONFIDENTIAL");
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.indent_twips, 720);
                assert_eq!(p.line_spacing_pct, 150);
                assert_eq!(p.runs.len(), 2);
                assert_eq!(p.runs[1].hyperlink, "https://hms.pro.vn/docs");
            }
            _ => panic!("expected paragraph"),
        }
    }

    #[test]
    fn docx_roundtrip_preserves_footnotes_and_dynamic_page_field() {
        let doc = WordDocumentModel {
            blocks: vec![WordBlock::Paragraph(WordParagraph {
                runs: vec![WordRun {
                    text: "Đoạn có chú thích chân trang.".into(),
                    ..Default::default()
                }],
                ..Default::default()
            })],
            footer_text: "Trang {PAGE}".into(),
            footnotes: vec![WordFootnote {
                id: 1,
                text: "Nguồn dữ liệu nội bộ HMS".into(),
                block_index: 0,
            }],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let ftr = read_zip_text(&mut archive, "word/footer1.xml").unwrap();
        assert!(ftr.contains("PAGE \\* MERGEFORMAT"));
        assert!(archive.by_name("word/footnotes.xml").is_ok());

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(back.footer_text, "Trang {PAGE}");
        assert_eq!(back.footnotes.len(), 1);
        assert_eq!(back.footnotes[0].text, "Nguồn dữ liệu nội bộ HMS");
        assert_eq!(back.footnotes[0].block_index, 0);
    }

    #[test]
    fn docx_roundtrip_preserves_page_borders_and_track_revisions() {
        let doc = WordDocumentModel {
            blocks: vec![WordBlock::Paragraph(WordParagraph {
                runs: vec![
                    WordRun {
                        text: "Bản gốc ".into(),
                        ..Default::default()
                    },
                    WordRun {
                        text: "đã xóa".into(),
                        revision: "del".into(),
                        strike: true,
                        ..Default::default()
                    },
                    WordRun {
                        text: " mới thêm".into(),
                        revision: "ins".into(),
                        underline: true,
                        ..Default::default()
                    },
                ],
                ..Default::default()
            })],
            page_setup: WordPageSetup {
                page_border_color: "#185ABD".into(),
                page_border_sz: 12,
                ..Default::default()
            },
            track_changes: true,
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let settings = read_zip_text(&mut archive, "word/settings.xml").unwrap();
        assert!(settings.contains("<w:trackRevisions/>"));
        let dxml = read_zip_text(&mut archive, "word/document.xml").unwrap();
        assert!(dxml.contains("<w:pgBorders"));
        assert!(dxml.contains(r#"w:color="185ABD""#));
        assert!(dxml.contains(r#"<w:del w:id="1""#));
        assert!(dxml.contains(r#"<w:ins w:id="2""#));

        let back = read_docx_bytes(&bytes).unwrap();
        assert!(back.track_changes);
        assert_eq!(back.page_setup.page_border_color.to_uppercase(), "#185ABD");
        assert_eq!(back.page_setup.page_border_sz, 12);
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.runs.len(), 3);
                assert_eq!(p.runs[1].revision, "del");
                assert_eq!(p.runs[2].revision, "ins");
            }
            _ => panic!("expected paragraph"),
        }
    }

    #[test]
    fn rtf_roundtrip_preserves_vietnamese_unicode() {
        let doc = WordDocumentModel {
            blocks: vec![WordBlock::Paragraph(WordParagraph {
                runs: vec![WordRun {
                    text: "Cộng hòa xã hội".into(),
                    bold: true,
                    ..Default::default()
                }],
                ..Default::default()
            })],
            ..Default::default()
        };
        let rtf = doc_to_rtf(&doc);
        let back = rtf_to_doc(&rtf);
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => assert_eq!(p.runs[0].text, "Cộng hòa xã hội"),
            _ => panic!("expected paragraph"),
        }
    }

    #[test]
    fn docx_table_emits_tblgrid_and_rtf_exports_table() {
        let doc = WordDocumentModel {
            blocks: vec![WordBlock::Table(WordTable {
                rows: vec![
                    vec![
                        WordTableCell {
                            text: "Cột 1".into(),
                            bold: true,
                            shading: "#D9E1F2".into(),
                            ..Default::default()
                        },
                        WordTableCell {
                            text: "Cột 2".into(),
                            bold: true,
                            shading: "#D9E1F2".into(),
                            ..Default::default()
                        },
                    ],
                    vec![
                        WordTableCell {
                            text: "Giá trị A".into(),
                            ..Default::default()
                        },
                        WordTableCell {
                            text: "Giá trị B".into(),
                            ..Default::default()
                        },
                    ],
                ],
                header_row: true,
                ..Default::default()
            })],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut archive, "word/document.xml").unwrap();
        assert!(dxml.contains("<w:tblW "));
        assert!(dxml.contains("<w:tblGrid>"));
        assert!(dxml.contains("<w:gridCol "));
        assert!(dxml.contains("<w:tcW "));
        assert!(dxml.contains("<w:tblCellMar>"));

        let rtf = doc_to_rtf(&doc);
        assert!(rtf.contains("\\trowd"));
        assert!(rtf.contains("\\cellx"));
        assert!(rtf.contains("\\row"));
    }

    #[test]
    fn docx_roundtrip_preserves_paragraph_shading_and_space_after() {
        let doc = WordDocumentModel {
            blocks: vec![WordBlock::Paragraph(WordParagraph {
                shading: "#EFF6FF".into(),
                space_after_twips: 240,
                line_spacing_pct: 125,
                runs: vec![WordRun {
                    text: "Đoạn có tô nền chuẩn Word 16".into(),
                    ..Default::default()
                }],
                ..Default::default()
            })],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut archive, "word/document.xml").unwrap();
        assert!(dxml.contains(r#"<w:shd w:val="clear" w:color="auto" w:fill="EFF6FF"/>"#));
        assert!(dxml.contains(r#"w:after="240""#));
        let back = read_docx_bytes(&bytes).unwrap();
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.shading.to_uppercase(), "#EFF6FF");
                assert_eq!(p.space_after_twips, 240);
                assert_eq!(p.line_spacing_pct, 125);
            }
            _ => panic!("expected paragraph"),
        }
    }

    #[test]
    fn docx_roundtrip_preserves_para_border_first_line_indent_and_bookmark() {
        let doc = WordDocumentModel {
            blocks: vec![WordBlock::Paragraph(WordParagraph {
                border_color: "#185ABD".into(),
                first_line_twips: 720,
                bookmark: "MucQuanTrong".into(),
                runs: vec![WordRun {
                    text: "Đoạn có khung viền, thụt đầu dòng và đánh dấu.".into(),
                    ..Default::default()
                }],
                ..Default::default()
            })],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut archive, "word/document.xml").unwrap();
        assert!(dxml.contains("<w:pBdr>"));
        assert!(dxml.contains(r#"w:firstLine="720""#));
        assert!(dxml.contains(r#"<w:bookmarkStart w:id="0" w:name="MucQuanTrong"/>"#));
        assert!(dxml.contains(r#"<w:bookmarkEnd w:id="0"/>"#));
        let back = read_docx_bytes(&bytes).unwrap();
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.border_color.to_uppercase(), "#185ABD");
                assert_eq!(p.first_line_twips, 720);
                assert_eq!(p.bookmark, "MucQuanTrong");
            }
            _ => panic!("expected paragraph"),
        }
    }

    #[test]
    fn docx_roundtrip_preserves_keep_next_space_before_tbl_header_and_core_props() {
        let doc = WordDocumentModel {
            doc_title: "Báo cáo Vòng 11".into(),
            doc_author: "HMS Studio".into(),
            doc_subject: "Kiểm thử OOXML".into(),
            doc_keywords: "hms,word16".into(),
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    style_id: "Heading1".into(),
                    keep_with_next: true,
                    space_before_twips: 240,
                    space_after_twips: 120,
                    runs: vec![WordRun {
                        text: "1. Tổng quan".into(),
                        bold: true,
                        ..Default::default()
                    }],
                    ..Default::default()
                }),
                WordBlock::Table(WordTable {
                    header_row: true,
                    rows: vec![
                        vec![
                            WordTableCell {
                                text: "Hạng mục".into(),
                                bold: true,
                                shading: "#D9E1F2".into(),
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "Kết quả".into(),
                                bold: true,
                                shading: "#D9E1F2".into(),
                                ..Default::default()
                            },
                        ],
                        vec![
                            WordTableCell {
                                text: "OOXML".into(),
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "Đạt".into(),
                                ..Default::default()
                            },
                        ],
                    ],
                    ..Default::default()
                }),
            ],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut archive, "word/document.xml").unwrap();
        let cxml = read_zip_text(&mut archive, "docProps/core.xml").unwrap();
        assert!(dxml.contains("<w:keepNext/>"));
        assert!(dxml.contains(r#"w:before="240""#));
        assert!(dxml.contains("<w:trPr><w:tblHeader/></w:trPr>"));
        assert!(cxml.contains("<dc:title>Báo cáo Vòng 11</dc:title>"));
        assert!(cxml.contains("<dc:creator>HMS Studio</dc:creator>"));
        assert!(cxml.contains("<cp:keywords>hms,word16</cp:keywords>"));

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(back.doc_title, "Báo cáo Vòng 11");
        assert_eq!(back.doc_author, "HMS Studio");
        assert_eq!(back.doc_subject, "Kiểm thử OOXML");
        assert_eq!(back.doc_keywords, "hms,word16");
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert!(p.keep_with_next);
                assert_eq!(p.space_before_twips, 240);
                assert_eq!(p.space_after_twips, 120);
            }
            _ => panic!("expected paragraph"),
        }
        match &back.blocks[1] {
            WordBlock::Table(t) => assert!(t.header_row),
            _ => panic!("expected table"),
        }
    }

    #[test]
    fn docx_roundtrip_preserves_hanging_indent_keep_lines_all_caps_and_bottom_border() {
        let doc = WordDocumentModel {
            blocks: vec![WordBlock::Paragraph(WordParagraph {
                hanging_twips: 720,
                keep_lines_together: true,
                border_color: "#185ABD".into(),
                border_bottom_only: true,
                runs: vec![WordRun {
                    text: "Tài liệu tham khảo HMS".into(),
                    all_caps: true,
                    ..Default::default()
                }],
                ..Default::default()
            })],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut archive, "word/document.xml").unwrap();
        assert!(dxml.contains("<w:keepLines/>"));
        assert!(dxml.contains(
            r#"<w:pBdr><w:bottom w:val="single" w:sz="12" w:space="1" w:color="185ABD"/></w:pBdr>"#
        ));
        assert!(dxml.contains(r#"w:left="720" w:hanging="720""#));
        assert!(dxml.contains("<w:caps/>"));

        let back = read_docx_bytes(&bytes).unwrap();
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.hanging_twips, 720);
                assert_eq!(p.indent_twips, 720);
                assert!(p.keep_lines_together);
                assert_eq!(p.border_color.to_uppercase(), "#185ABD");
                assert!(p.border_bottom_only);
                assert!(p.runs[0].all_caps);
            }
            _ => panic!("expected paragraph"),
        }
    }

    #[test]
    fn docx_roundtrip_preserves_font_table_small_caps_dstrike_tracking_tabs_and_merged_table_cells()
    {
        let doc = WordDocumentModel {
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    right_tab_pos_twips: 9000,
                    right_tab_leader: "dot".into(),
                    runs: vec![
                        WordRun {
                            text: "Chương 1: Tổng quan\t12".into(),
                            small_caps: true,
                            char_spacing_twips: 40,
                            ..Default::default()
                        },
                        WordRun {
                            text: " [bản cũ]".into(),
                            double_strike: true,
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                }),
                WordBlock::Table(WordTable {
                    header_row: true,
                    rows: vec![
                        vec![
                            WordTableCell {
                                text: "Tiêu đề gộp 2 cột".into(),
                                bold: true,
                                shading: "#D9E1F2".into(),
                                align: "center".into(),
                                col_span: 2,
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "Thành tiền".into(),
                                bold: true,
                                shading: "#D9E1F2".into(),
                                align: "right".into(),
                                col_span: 1,
                                ..Default::default()
                            },
                        ],
                        vec![
                            WordTableCell {
                                text: "Mã A".into(),
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "SL 5".into(),
                                align: "center".into(),
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "1,200".into(),
                                align: "right".into(),
                                ..Default::default()
                            },
                        ],
                    ],
                    ..Default::default()
                }),
            ],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        assert!(archive.by_name("word/fontTable.xml").is_ok());
        let dxml = read_zip_text(&mut archive, "word/document.xml").unwrap();
        assert!(dxml.contains("<w:smallCaps/>"));
        assert!(dxml.contains("<w:dstrike/>"));
        assert!(dxml.contains(r#"<w:spacing w:val="40"/>"#));
        assert!(
            dxml.contains(r#"<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9000"/></w:tabs>"#)
        );
        assert!(dxml.contains("<w:tab/>"));
        assert!(dxml.contains(r#"<w:gridSpan w:val="2"/>"#));
        assert!(dxml.contains(r#"<w:jc w:val="right"/>"#));

        let back = read_docx_bytes(&bytes).unwrap();
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.right_tab_pos_twips, 9000);
                assert_eq!(p.right_tab_leader, "dot");
                assert!(p.runs[0].small_caps);
                assert_eq!(p.runs[0].char_spacing_twips, 40);
                assert_eq!(p.runs[0].text, "Chương 1: Tổng quan\t12");
                assert!(p.runs[1].double_strike);
            }
            _ => panic!("expected paragraph"),
        }
        match &back.blocks[1] {
            WordBlock::Table(t) => {
                assert_eq!(t.rows[0][0].col_span, 2);
                assert_eq!(t.rows[0][0].align, "center");
                assert_eq!(t.rows[0][1].align, "right");
                assert_eq!(t.rows[1][2].align, "right");
            }
            _ => panic!("expected table"),
        }
    }

    #[test]
    fn docx_roundtrip_preserves_theme_websettings_titlepg_colsep_right_indent_and_cell_vmerge_valign(
    ) {
        let ps = WordPageSetup {
            columns: 2,
            column_line_between: true,
            ..Default::default()
        };
        let doc = WordDocumentModel {
            header_text: "Tiêu đề thường".into(),
            footer_text: "Chân trang {PAGE}".into(),
            different_first_page: true,
            first_header_text: "Bìa đầu trang".into(),
            first_footer_text: "Bản quyền HMS".into(),
            page_setup: ps,
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    indent_twips: 720,
                    right_indent_twips: 540,
                    runs: vec![WordRun {
                        text: "Đoạn trích dẫn thụt lề hai phía.".into(),
                        ..Default::default()
                    }],
                    ..Default::default()
                }),
                WordBlock::Table(WordTable {
                    header_row: false,
                    rows: vec![
                        vec![
                            WordTableCell {
                                text: "Nhóm gộp dọc".into(),
                                bold: true,
                                v_align: "center".into(),
                                v_merge: "restart".into(),
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "Dòng 1".into(),
                                ..Default::default()
                            },
                        ],
                        vec![
                            WordTableCell {
                                text: String::new(),
                                v_merge: "continue".into(),
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "Dòng 2".into(),
                                v_align: "bottom".into(),
                                ..Default::default()
                            },
                        ],
                    ],
                    ..Default::default()
                }),
            ],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        assert!(archive.by_name("word/theme/theme1.xml").is_ok());
        assert!(archive.by_name("word/webSettings.xml").is_ok());
        assert!(archive.by_name("word/header2.xml").is_ok());
        assert!(archive.by_name("word/footer2.xml").is_ok());
        let dxml = read_zip_text(&mut archive, "word/document.xml").unwrap();
        assert!(dxml.contains("<w:titlePg/>"));
        assert!(dxml.contains(r#"w:sep="1""#));
        assert!(dxml.contains(r#"w:right="540""#));
        assert!(dxml.contains(r#"<w:vMerge w:val="restart"/>"#));
        assert!(dxml.contains("<w:vMerge/>"));
        assert!(dxml.contains(r#"<w:vAlign w:val="center"/>"#));
        assert!(dxml.contains(r#"<w:vAlign w:val="bottom"/>"#));

        let back = read_docx_bytes(&bytes).unwrap();
        assert!(back.different_first_page);
        assert_eq!(back.header_text, "Tiêu đề thường");
        assert_eq!(back.first_header_text, "Bìa đầu trang");
        assert_eq!(back.first_footer_text, "Bản quyền HMS");
        assert_eq!(back.page_setup.columns, 2);
        assert!(back.page_setup.column_line_between);
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.indent_twips, 720);
                assert_eq!(p.right_indent_twips, 540);
            }
            _ => panic!("expected paragraph"),
        }
        match &back.blocks[1] {
            WordBlock::Table(t) => {
                assert_eq!(t.rows[0][0].v_merge, "restart");
                assert_eq!(t.rows[0][0].v_align, "center");
                assert_eq!(t.rows[1][0].v_merge, "continue");
                assert_eq!(t.rows[1][1].v_align, "bottom");
            }
            _ => panic!("expected table"),
        }
    }

    #[test]
    fn docx_roundtrip_preserves_endnotes_odd_even_pgnum_fields_underline_style_and_table_align_widths(
    ) {
        let ps = WordPageSetup {
            page_number_start: 5,
            ..Default::default()
        };
        let doc = WordDocumentModel {
            header_text: "Tiêu đề trang lẻ".into(),
            footer_text: "Trang {PAGE} / {NUMPAGES}".into(),
            different_odd_even: true,
            even_header_text: "Tiêu đề trang chẵn".into(),
            even_footer_text: "Chân trang chẵn {PAGE}".into(),
            endnotes: vec![WordEndnote {
                id: 1,
                text: "Chú thích cuối tài liệu R15".into(),
                block_index: 0,
            }],
            page_setup: ps,
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    runs: vec![
                        WordRun {
                            text: "Gạch đôi ".into(),
                            underline: true,
                            underline_style: "double".into(),
                            ..Default::default()
                        },
                        WordRun {
                            text: "Gạch sóng".into(),
                            underline: true,
                            underline_style: "wave".into(),
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                }),
                WordBlock::Table(WordTable {
                    header_row: false,
                    align: "center".into(),
                    col_widths_twips: vec![2880, 4320],
                    rows: vec![vec![
                        WordTableCell {
                            text: "Cột 1".into(),
                            ..Default::default()
                        },
                        WordTableCell {
                            text: "Cột 2".into(),
                            ..Default::default()
                        },
                    ]],
                    ..Default::default()
                }),
            ],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        assert!(archive.by_name("word/endnotes.xml").is_ok());
        assert!(archive.by_name("word/header3.xml").is_ok());
        assert!(archive.by_name("word/footer3.xml").is_ok());
        let sxml = read_zip_text(&mut archive, "word/settings.xml").unwrap();
        assert!(sxml.contains("<w:evenAndOddHeaders/>"));
        let fxml = read_zip_text(&mut archive, "word/footer1.xml").unwrap();
        assert!(fxml.contains("PAGE"));
        assert!(fxml.contains("NUMPAGES"));
        let dxml = read_zip_text(&mut archive, "word/document.xml").unwrap();
        assert!(dxml.contains(r#"<w:u w:val="double"/>"#));
        assert!(dxml.contains(r#"<w:u w:val="wave"/>"#));
        assert!(dxml.contains(r#"<w:endnoteReference w:id="1"/>"#));
        assert!(dxml.contains(r#"<w:pgNumType w:start="5"/>"#));
        assert!(dxml.contains(r#"<w:jc w:val="center"/>"#));
        assert!(dxml.contains(r#"<w:gridCol w:w="2880"/>"#));
        assert!(dxml.contains(r#"<w:gridCol w:w="4320"/>"#));

        let back = read_docx_bytes(&bytes).unwrap();
        assert!(back.different_odd_even);
        assert_eq!(back.header_text, "Tiêu đề trang lẻ");
        assert_eq!(back.even_header_text, "Tiêu đề trang chẵn");
        assert_eq!(back.even_footer_text, "Chân trang chẵn {PAGE}");
        assert_eq!(back.footer_text, "Trang {PAGE} / {NUMPAGES}");
        assert_eq!(back.page_setup.page_number_start, 5);
        assert_eq!(back.endnotes.len(), 1);
        assert_eq!(back.endnotes[0].text, "Chú thích cuối tài liệu R15");
        assert_eq!(back.endnotes[0].block_index, 0);
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.runs[0].underline_style, "double");
                assert_eq!(p.runs[1].underline_style, "wave");
            }
            _ => panic!("expected paragraph"),
        }
        match &back.blocks[1] {
            WordBlock::Table(t) => {
                assert_eq!(t.align, "center");
                assert_eq!(t.col_widths_twips, vec![2880, 4320]);
            }
            _ => panic!("expected table"),
        }
    }

    #[test]
    fn docx_roundtrip_preserves_vml_watermark_drop_cap_toc_gutter_line_nums_and_table_banding() {
        let ps = WordPageSetup {
            gutter_twips: 720,
            line_numbering: true,
            line_num_count_by: 2,
            line_num_restart: "newPage".into(),
            ..Default::default()
        };
        let doc = WordDocumentModel {
            watermark: "CONFIDENTIAL".into(),
            page_setup: ps,
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    is_toc: true,
                    runs: vec![WordRun {
                        text: "Chapter 1\t1".into(),
                        ..Default::default()
                    }],
                    ..Default::default()
                }),
                WordBlock::Paragraph(WordParagraph {
                    drop_cap_lines: 3,
                    widow_control: true,
                    runs: vec![WordRun {
                        text: "Once upon a time in HMS-EDOC Round 16.".into(),
                        ..Default::default()
                    }],
                    ..Default::default()
                }),
                WordBlock::Table(WordTable {
                    header_row: true,
                    banded_rows: true,
                    border_color: "#185ABD".into(),
                    rows: vec![
                        vec![
                            WordTableCell {
                                text: "H1".into(),
                                bold: true,
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "H2".into(),
                                bold: true,
                                ..Default::default()
                            },
                        ],
                        vec![
                            WordTableCell {
                                text: "A".into(),
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "B".into(),
                                ..Default::default()
                            },
                        ],
                        vec![
                            WordTableCell {
                                text: "C".into(),
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "D".into(),
                                ..Default::default()
                            },
                        ],
                    ],
                    ..Default::default()
                }),
            ],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let h1 = read_zip_text(&mut archive, "word/header1.xml").unwrap();
        assert!(h1.contains("PowerPlusWaterMarkObject1"));
        assert!(h1.contains(r#"string="CONFIDENTIAL""#));
        let dxml = read_zip_text(&mut archive, "word/document.xml").unwrap();
        assert!(dxml.contains(r#"w:dropCap="drop" w:lines="3""#));
        assert!(dxml.contains("<w:widowControl/>"));
        assert!(dxml.contains("TOC \\o"));
        assert!(dxml.contains(r#"w:gutter="720""#));
        assert!(dxml.contains(r#"<w:lnNumType w:countBy="2" w:restart="newPage"/>"#));
        assert!(dxml.contains(r#"w:noHBand="0""#));
        assert!(dxml.contains(r#"w:color="185ABD""#));

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(back.watermark, "CONFIDENTIAL");
        assert_eq!(back.header_text, "");
        assert_eq!(back.page_setup.gutter_twips, 720);
        assert!(back.page_setup.line_numbering);
        assert_eq!(back.page_setup.line_num_count_by, 2);
        assert_eq!(back.page_setup.line_num_restart, "newPage");
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => assert!(p.is_toc),
            _ => panic!("expected TOC paragraph"),
        }
        match &back.blocks[1] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.drop_cap_lines, 3);
                assert!(p.widow_control);
                let txt: String = p.runs.iter().map(|r| r.text.as_str()).collect();
                assert_eq!(txt, "Once upon a time in HMS-EDOC Round 16.");
            }
            _ => panic!("expected drop cap paragraph"),
        }
        match &back.blocks[2] {
            WordBlock::Table(t) => {
                assert!(t.banded_rows);
                assert_eq!(t.border_color.to_uppercase(), "#185ABD");
            }
            _ => panic!("expected table"),
        }
    }

    #[test]
    fn docx_roundtrip_preserves_internal_anchor_multilevel_list_caption_and_cross_ref() {
        let doc = WordDocumentModel {
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    style_id: "Heading1".into(),
                    bookmark: "SecAlpha".into(),
                    runs: vec![WordRun {
                        text: "Mục tiêu Vòng 17".into(),
                        ..Default::default()
                    }],
                    ..Default::default()
                }),
                WordBlock::Paragraph(WordParagraph {
                    runs: vec![WordRun {
                        text: "Nhảy tới Mục tiêu".into(),
                        hyperlink: "#SecAlpha".into(),
                        color: "#0563C1".into(),
                        underline: true,
                        ..Default::default()
                    }],
                    ..Default::default()
                }),
                WordBlock::Paragraph(WordParagraph {
                    list_kind: "bullet".into(),
                    list_level: 2,
                    runs: vec![WordRun {
                        text: "Mục danh sách cấp 2".into(),
                        ..Default::default()
                    }],
                    ..Default::default()
                }),
                WordBlock::Paragraph(WordParagraph {
                    caption_kind: "Figure".into(),
                    runs: vec![WordRun {
                        text: "Figure 1: Sơ đồ kiến trúc HMS".into(),
                        ..Default::default()
                    }],
                    ..Default::default()
                }),
                WordBlock::Paragraph(WordParagraph {
                    runs: vec![
                        WordRun {
                            text: "Xem ".into(),
                            ..Default::default()
                        },
                        WordRun {
                            text: "Mục tiêu Vòng 17".into(),
                            ref_target: "SecAlpha".into(),
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                }),
            ],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut archive, "word/document.xml").unwrap();
        let rels = read_zip_text(&mut archive, "word/_rels/document.xml.rels").unwrap();
        let num_xml = read_zip_text(&mut archive, "word/numbering.xml").unwrap();
        assert!(dxml.contains(r#"<w:hyperlink w:anchor="SecAlpha" w:history="1">"#));
        assert!(!rels.contains("#SecAlpha"));
        assert!(dxml.contains(r#"<w:ilvl w:val="2"/>"#));
        assert!(num_xml.contains(r#"w:ilvl="2""#));
        assert!(dxml.contains("SEQ Figure"));
        assert!(dxml.contains("REF SecAlpha \\h"));

        let back = read_docx_bytes(&bytes).unwrap();
        match &back.blocks[1] {
            WordBlock::Paragraph(p) => assert_eq!(p.runs[0].hyperlink, "#SecAlpha"),
            _ => panic!("expected anchor hyperlink paragraph"),
        }
        match &back.blocks[2] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.list_kind, "bullet");
                assert_eq!(p.list_level, 2);
            }
            _ => panic!("expected multi-level list paragraph"),
        }
        match &back.blocks[3] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.caption_kind, "Figure");
                let txt: String = p.runs.iter().map(|r| r.text.as_str()).collect();
                assert_eq!(txt, "Figure 1: Sơ đồ kiến trúc HMS");
            }
            _ => panic!("expected caption paragraph"),
        }
        match &back.blocks[4] {
            WordBlock::Paragraph(p) => {
                assert!(p.runs.iter().any(|r| r.ref_target == "SecAlpha"));
            }
            _ => panic!("expected cross-reference paragraph"),
        }
    }

    #[test]
    fn r18_tooltip_table_height_padding_and_footnote_fmt_roundtrip() {
        let doc = WordDocumentModel {
            footnote_num_fmt: "lowerRoman".into(),
            footnotes: vec![WordFootnote {
                id: 1,
                text: "Chú thích số La Mã".into(),
                block_index: 0,
            }],
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    runs: vec![WordRun {
                        text: "Trang chủ HMS".into(),
                        hyperlink: "https://hms.pro.vn".into(),
                        hyperlink_tooltip: "Mở cổng thông tin HMS".into(),
                        ..Default::default()
                    }],
                    ..Default::default()
                }),
                WordBlock::Table(WordTable {
                    header_row: true,
                    row_height_twips: 560,
                    cell_margin_twips: 160,
                    rows: vec![
                        vec![
                            WordTableCell {
                                text: "Cột 1".into(),
                                bold: true,
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "Cột 2".into(),
                                bold: true,
                                ..Default::default()
                            },
                        ],
                        vec![
                            WordTableCell {
                                text: "Giá trị A".into(),
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "Giá trị B".into(),
                                ..Default::default()
                            },
                        ],
                    ],
                    ..Default::default()
                }),
            ],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut archive, "word/document.xml").unwrap();
        let sxml = read_zip_text(&mut archive, "word/settings.xml").unwrap();
        assert!(dxml.contains(r#"w:tooltip="Mở cổng thông tin HMS""#));
        assert!(dxml.contains(r#"<w:trHeight w:val="560" w:hRule="atLeast"/>"#));
        assert!(dxml.contains(r#"<w:top w:w="160" w:type="dxa"/>"#));
        assert!(dxml.contains(r#"<w:footnotePr><w:numFmt w:val="lowerRoman"/></w:footnotePr>"#));
        assert!(sxml.contains(r#"<w:numFmt w:val="lowerRoman"/>"#));

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(back.footnote_num_fmt, "lowerRoman");
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.runs[0].hyperlink, "https://hms.pro.vn");
                assert_eq!(p.runs[0].hyperlink_tooltip, "Mở cổng thông tin HMS");
            }
            _ => panic!("expected hyperlink paragraph"),
        }
        match &back.blocks[1] {
            WordBlock::Table(t) => {
                assert_eq!(t.row_height_twips, 560);
                assert_eq!(t.cell_margin_twips, 160);
            }
            _ => panic!("expected table"),
        }
    }

    #[test]
    fn r19_protection_mirror_margins_border_style_and_run_shading_roundtrip() {
        let ps = WordPageSetup {
            header_dist_twips: 540,
            footer_dist_twips: 500,
            ..Default::default()
        };
        let doc = WordDocumentModel {
            read_only_protection: true,
            mirror_margins: true,
            page_setup: ps,
            blocks: vec![WordBlock::Paragraph(WordParagraph {
                border_color: "#185ABD".into(),
                border_style: "double".into(),
                border_bottom_only: true,
                runs: vec![WordRun {
                    text: "Phạm vi bảo vệ Round 19".into(),
                    shading: "#E0F2FE".into(),
                    bold: true,
                    ..Default::default()
                }],
                ..Default::default()
            })],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut archive, "word/document.xml").unwrap();
        let sxml = read_zip_text(&mut archive, "word/settings.xml").unwrap();
        assert!(sxml.contains("<w:mirrorMargins/>"));
        assert!(sxml.contains(r#"<w:documentProtection w:edit="readOnly" w:enforcement="1"/>"#));
        assert!(dxml.contains(r#"w:header="540" w:footer="500""#));
        assert!(
            dxml.contains(r#"<w:bottom w:val="double" w:sz="12" w:space="1" w:color="185ABD"/>"#)
        );
        assert!(dxml.contains(r#"<w:shd w:val="clear" w:color="auto" w:fill="E0F2FE"/>"#));

        let back = read_docx_bytes(&bytes).unwrap();
        assert!(back.read_only_protection);
        assert!(back.mirror_margins);
        assert_eq!(back.page_setup.header_dist_twips, 540);
        assert_eq!(back.page_setup.footer_dist_twips, 500);
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.border_style, "double");
                assert!(p.border_bottom_only);
                assert_eq!(p.runs[0].shading.to_uppercase(), "#E0F2FE");
            }
            _ => panic!("expected paragraph"),
        }
    }

    #[test]
    fn r20_cant_split_exact_spacing_custom_props_and_app_stats() {
        let mut cprops = HashMap::new();
        cprops.insert("ProjectCode".to_string(), "HMS-2026-R20".to_string());
        cprops.insert("Department".to_string(), "Kỹ thuật lõi".to_string());
        let doc = WordDocumentModel {
            custom_props: cprops,
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    line_spacing_exact_twips: 360,
                    runs: vec![WordRun {
                        text: "Đoạn văn giãn dòng chính xác 18pt".into(),
                        ..Default::default()
                    }],
                    ..Default::default()
                }),
                WordBlock::Table(WordTable {
                    cant_split_rows: true,
                    caption: "Bảng tổng hợp tiến độ R20".into(),
                    rows: vec![vec![
                        WordTableCell {
                            text: "Hạng mục".into(),
                            bold: true,
                            ..Default::default()
                        },
                        WordTableCell {
                            text: "Kết quả".into(),
                            bold: true,
                            ..Default::default()
                        },
                    ]],
                    ..Default::default()
                }),
            ],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut archive, "word/document.xml").unwrap();
        let axml = read_zip_text(&mut archive, "docProps/app.xml").unwrap();
        let cxml = read_zip_text(&mut archive, "docProps/custom.xml").unwrap();
        assert!(dxml.contains(r#"w:line="360" w:lineRule="exact""#));
        assert!(dxml.contains("<w:cantSplit/>"));
        assert!(dxml.contains(r#"<w:tblCaption w:val="Bảng tổng hợp tiến độ R20"/>"#));
        assert!(axml.contains("<Characters>"));
        assert!(axml.contains("<Lines>"));
        assert!(cxml.contains(r#"name="ProjectCode""#));

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(
            back.custom_props.get("ProjectCode").map(String::as_str),
            Some("HMS-2026-R20")
        );
        assert_eq!(
            back.custom_props.get("Department").map(String::as_str),
            Some("Kỹ thuật lõi")
        );
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => assert_eq!(p.line_spacing_exact_twips, 360),
            _ => panic!("expected paragraph"),
        }
        match &back.blocks[1] {
            WordBlock::Table(t) => {
                assert!(t.cant_split_rows);
                assert_eq!(t.caption, "Bảng tổng hợp tiến độ R20");
            }
            _ => panic!("expected table"),
        }
    }

    #[test]
    fn r21_omml_equation_at_least_hidden_lang_and_category_roundtrip() {
        let doc = WordDocumentModel {
            doc_category: "Engineering Spec".into(),
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    equation_omml: "E = mc^2 + (a+b)/c + sqrt(x_1)".into(),
                    ..Default::default()
                }),
                WordBlock::Paragraph(WordParagraph {
                    line_spacing_at_least_twips: 400,
                    runs: vec![
                        WordRun {
                            text: "Ghi chú ẩn nội bộ".into(),
                            hidden: true,
                            lang: "vi-VN".into(),
                            ..Default::default()
                        },
                        WordRun {
                            text: " - nội dung hiển thị".into(),
                            lang: "vi-VN".into(),
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                }),
            ],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut archive, "word/document.xml").unwrap();
        let cxml = read_zip_text(&mut archive, "docProps/core.xml").unwrap();
        assert!(dxml.contains("<m:oMathPara><m:oMath>"));
        assert!(dxml.contains("<m:sSup>"));
        assert!(dxml.contains("<m:f>"));
        assert!(dxml.contains("<m:rad>"));
        assert!(dxml.contains(r#"w:line="400" w:lineRule="atLeast""#));
        assert!(dxml.contains("<w:vanish/>"));
        assert!(dxml.contains(r#"<w:lang w:val="vi-VN"/>"#));
        assert!(cxml.contains("<cp:category>Engineering Spec</cp:category>"));

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(back.doc_category, "Engineering Spec");
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert!(p.equation_omml.contains("c^2"));
                assert!(p.equation_omml.contains("/c"));
                assert!(p.equation_omml.contains("sqrt(x_1)"));
            }
            _ => panic!("expected equation paragraph"),
        }
        match &back.blocks[1] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.line_spacing_at_least_twips, 400);
                assert!(p.runs[0].hidden);
                assert_eq!(p.runs[0].lang, "vi-VN");
                assert!(!p.runs[1].hidden);
            }
            _ => panic!("expected paragraph"),
        }
    }

    #[test]
    fn r22_outline_lvl_text_effects_valign_pgnumfmt_vertical_cell_and_core_roundtrip() {
        let ps = WordPageSetup {
            page_number_start: 3,
            page_number_fmt: "lowerRoman".into(),
            vertical_align: "center".into(),
            ..Default::default()
        };
        let doc = WordDocumentModel {
            doc_description: "Round 22 Word 16 Parity".into(),
            doc_status: "Final".into(),
            page_setup: ps,
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    outline_level: 2,
                    runs: vec![
                        WordRun {
                            text: "Shadow Raised".into(),
                            shadow: true,
                            position_half_pt: 8,
                            ..Default::default()
                        },
                        WordRun {
                            text: " Outlined".into(),
                            outline: true,
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                }),
                WordBlock::Table(WordTable {
                    rows: vec![vec![
                        WordTableCell {
                            text: "VERTICAL".into(),
                            bold: true,
                            text_direction: "tbRl".into(),
                            ..Default::default()
                        },
                        WordTableCell {
                            text: "Normal".into(),
                            ..Default::default()
                        },
                    ]],
                    ..Default::default()
                }),
            ],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut archive, "word/document.xml").unwrap();
        let cxml = read_zip_text(&mut archive, "docProps/core.xml").unwrap();
        assert!(dxml.contains(r#"<w:outlineLvl w:val="1"/>"#));
        assert!(dxml.contains("<w:shadow/>"));
        assert!(dxml.contains("<w:outline/>"));
        assert!(dxml.contains(r#"<w:position w:val="8"/>"#));
        assert!(dxml.contains(r#"<w:textDirection w:val="tbRl"/>"#));
        assert!(dxml.contains(r#"<w:pgNumType w:fmt="lowerRoman" w:start="3"/>"#));
        assert!(dxml.contains(r#"<w:vAlign w:val="center"/>"#));
        assert!(cxml.contains("<dc:description>Round 22 Word 16 Parity</dc:description>"));
        assert!(cxml.contains("<cp:contentStatus>Final</cp:contentStatus>"));

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(back.doc_description, "Round 22 Word 16 Parity");
        assert_eq!(back.doc_status, "Final");
        assert_eq!(back.page_setup.page_number_fmt, "lowerRoman");
        assert_eq!(back.page_setup.page_number_start, 3);
        assert_eq!(back.page_setup.vertical_align, "center");
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.outline_level, 2);
                assert!(p.runs[0].shadow);
                assert_eq!(p.runs[0].position_half_pt, 8);
                assert!(p.runs[1].outline);
            }
            _ => panic!("expected paragraph"),
        }
        match &back.blocks[1] {
            WordBlock::Table(t) => {
                assert_eq!(t.rows[0][0].text_direction, "tbRl");
            }
            _ => panic!("expected table"),
        }
    }

    #[test]
    fn r23_scale_emboss_imprint_rtl_diag_cell_hyphen_tabstop_colspace_roundtrip() {
        let doc = WordDocumentModel {
            auto_hyphenation: true,
            hyphenation_zone_twips: 420,
            default_tab_stop_twips: 576,
            page_setup: WordPageSetup {
                columns: 2,
                column_line_between: true,
                column_space_twips: 480,
                ..WordPageSetup::default()
            },
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    rtl: true,
                    runs: vec![
                        WordRun {
                            text: "Scaled Embossed".into(),
                            scale_pct: 125,
                            emboss: true,
                            ..WordRun::default()
                        },
                        WordRun {
                            text: " Imprint".into(),
                            imprint: true,
                            ..WordRun::default()
                        },
                    ],
                    ..WordParagraph::default()
                }),
                WordBlock::Table(WordTable {
                    rows: vec![vec![
                        WordTableCell {
                            text: "Header / Metric".into(),
                            diagonal_border: "tl2br".into(),
                            ..WordTableCell::default()
                        },
                        WordTableCell {
                            text: "Upward".into(),
                            diagonal_border: "tr2bl".into(),
                            ..WordTableCell::default()
                        },
                    ]],
                    ..WordTable::default()
                }),
            ],
            ..WordDocumentModel::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        let sxml = read_zip_text(&mut zf, "word/settings.xml").unwrap();
        assert!(dxml.contains("<w:bidi/>"));
        assert!(dxml.contains("<w:emboss/>"));
        assert!(dxml.contains("<w:imprint/>"));
        assert!(dxml.contains(r#"<w:w w:val="125"/>"#));
        assert!(dxml.contains("<w:tl2br "));
        assert!(dxml.contains("<w:tr2bl "));
        assert!(dxml.contains(r#"w:space="480""#));
        assert!(sxml.contains("<w:autoHyphenation/>"));
        assert!(sxml.contains(r#"<w:hyphenationZone w:val="420"/>"#));
        assert!(sxml.contains(r#"<w:defaultTabStop w:val="576"/>"#));

        let back = read_docx_bytes(&bytes).unwrap();
        assert!(back.auto_hyphenation);
        assert_eq!(back.hyphenation_zone_twips, 420);
        assert_eq!(back.default_tab_stop_twips, 576);
        assert_eq!(back.page_setup.column_space_twips, 480);
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert!(p.rtl);
                assert_eq!(p.runs[0].scale_pct, 125);
                assert!(p.runs[0].emboss);
                assert!(p.runs[1].imprint);
            }
            _ => panic!("expected paragraph"),
        }
        match &back.blocks[1] {
            WordBlock::Table(t) => {
                assert_eq!(t.rows[0][0].diagonal_border, "tl2br");
                assert_eq!(t.rows[0][1].diagonal_border, "tr2bl");
            }
            _ => panic!("expected table"),
        }
    }

    #[test]
    fn r24_sdt_content_controls_kerning_layout_flags_and_cell_spacing_roundtrip() {
        let doc = WordDocumentModel {
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    suppress_line_numbers: true,
                    suppress_auto_hyphens: true,
                    mirror_indents: true,
                    runs: vec![WordRun {
                        text: "Kerned Heading".into(),
                        kern_half_pt: 24,
                        ..WordRun::default()
                    }],
                    ..WordParagraph::default()
                }),
                WordBlock::Paragraph(WordParagraph {
                    sdt_kind: "text".into(),
                    sdt_alias: "Employee Name".into(),
                    sdt_tag: "emp_name".into(),
                    runs: vec![WordRun {
                        text: "Nguyen Van A".into(),
                        ..WordRun::default()
                    }],
                    ..WordParagraph::default()
                }),
                WordBlock::Paragraph(WordParagraph {
                    sdt_kind: "dropdown".into(),
                    sdt_alias: "Department".into(),
                    sdt_tag: "dept".into(),
                    sdt_items: vec!["Engineering".into(), "Finance".into()],
                    runs: vec![WordRun {
                        text: "Engineering".into(),
                        ..WordRun::default()
                    }],
                    ..WordParagraph::default()
                }),
                WordBlock::Paragraph(WordParagraph {
                    sdt_kind: "date".into(),
                    sdt_alias: "Sign Date".into(),
                    sdt_tag: "sign_date".into(),
                    sdt_date_format: "yyyy-MM-dd".into(),
                    runs: vec![WordRun {
                        text: "2026-12-05".into(),
                        ..WordRun::default()
                    }],
                    ..WordParagraph::default()
                }),
                WordBlock::Table(WordTable {
                    cell_spacing_twips: 30,
                    rows: vec![vec![
                        WordTableCell {
                            text: "Cell 1".into(),
                            ..WordTableCell::default()
                        },
                        WordTableCell {
                            text: "Cell 2".into(),
                            ..WordTableCell::default()
                        },
                    ]],
                    ..WordTable::default()
                }),
            ],
            ..WordDocumentModel::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(dxml.contains("<w:suppressLineNumbers/>"));
        assert!(dxml.contains("<w:suppressAutoHyphens/>"));
        assert!(dxml.contains("<w:mirrorIndents/>"));
        assert!(dxml.contains(r#"<w:kern w:val="24"/>"#));
        assert!(dxml.contains(r#"<w:alias w:val="Employee Name"/>"#));
        assert!(dxml.contains("<w:dropDownList>"));
        assert!(dxml.contains(r#"<w:dateFormat w:val="yyyy-MM-dd"/>"#));
        assert!(dxml.contains(r#"<w:tblCellSpacing w:w="30" w:type="dxa"/>"#));

        let back = read_docx_bytes(&bytes).unwrap();
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert!(p.suppress_line_numbers);
                assert!(p.suppress_auto_hyphens);
                assert!(p.mirror_indents);
                assert_eq!(p.runs[0].kern_half_pt, 24);
            }
            _ => panic!("expected paragraph 0"),
        }
        match &back.blocks[1] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.sdt_kind, "text");
                assert_eq!(p.sdt_alias, "Employee Name");
                assert_eq!(p.sdt_tag, "emp_name");
            }
            _ => panic!("expected sdt text"),
        }
        match &back.blocks[2] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.sdt_kind, "dropdown");
                assert_eq!(p.sdt_items, vec!["Engineering", "Finance"]);
            }
            _ => panic!("expected sdt dropdown"),
        }
        match &back.blocks[3] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.sdt_kind, "date");
                assert_eq!(p.sdt_date_format, "yyyy-MM-dd");
            }
            _ => panic!("expected sdt date"),
        }
        match &back.blocks[4] {
            WordBlock::Table(t) => assert_eq!(t.cell_spacing_twips, 30),
            _ => panic!("expected table"),
        }
    }

    #[test]
    fn r25_word16_emphasis_char_border_rtl_pageref_and_tbl_look_roundtrip() {
        let doc = WordDocumentModel {
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    bookmark: "sec_intro".into(),
                    runs: vec![WordRun {
                        text: "Emphasized Bordered Text".into(),
                        emphasis_mark: "dot".into(),
                        char_border_color: "#1F4E79".into(),
                        char_border_style: "single".into(),
                        char_border_sz: 6,
                        rtl: true,
                        ..Default::default()
                    }],
                    ..Default::default()
                }),
                WordBlock::Paragraph(WordParagraph {
                    runs: vec![
                        WordRun {
                            text: "See page ".into(),
                            ..Default::default()
                        },
                        WordRun {
                            text: "1".into(),
                            pageref_target: "sec_intro".into(),
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                }),
                WordBlock::Table(WordTable {
                    rows: vec![
                        vec![
                            WordTableCell {
                                text: "Item".into(),
                                bold: true,
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "Score".into(),
                                bold: true,
                                ..Default::default()
                            },
                        ],
                        vec![
                            WordTableCell {
                                text: "Alpha".into(),
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "98".into(),
                                ..Default::default()
                            },
                        ],
                    ],
                    header_row: true,
                    last_row: true,
                    first_column: true,
                    last_column: true,
                    banded_rows: true,
                    banded_columns: true,
                    ..Default::default()
                }),
            ],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(dxml.contains(r#"<w:bdr w:val="single" w:sz="6" w:space="0" w:color="1F4E79"/>"#));
        assert!(dxml.contains(r#"<w:em w:val="dot"/>"#));
        assert!(dxml.contains("<w:rtl/>"));
        assert!(dxml.contains("PAGEREF sec_intro"));
        assert!(dxml.contains(r#"w:firstRow="1" w:lastRow="1" w:firstColumn="1" w:lastColumn="1" w:noHBand="0" w:noVBand="0""#));

        let back = read_docx_bytes(&bytes).unwrap();
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.bookmark, "sec_intro");
                assert_eq!(p.runs[0].emphasis_mark, "dot");
                assert_eq!(p.runs[0].char_border_color, "#1F4E79");
                assert_eq!(p.runs[0].char_border_style, "single");
                assert_eq!(p.runs[0].char_border_sz, 6);
                assert!(p.runs[0].rtl);
            }
            _ => panic!("expected p0"),
        }
        match &back.blocks[1] {
            WordBlock::Paragraph(p) => {
                assert!(p.runs.iter().any(|r| r.pageref_target == "sec_intro"));
            }
            _ => panic!("expected p1"),
        }
        match &back.blocks[2] {
            WordBlock::Table(t) => {
                assert!(
                    t.header_row
                        && t.last_row
                        && t.first_column
                        && t.last_column
                        && t.banded_rows
                        && t.banded_columns
                );
            }
            _ => panic!("expected table"),
        }
    }

    #[test]
    fn r26_word16_comments_extended_people_unequal_cols_tbl_desc_and_doc_fields_roundtrip() {
        let doc = WordDocumentModel {
            doc_author: "HMS Architect".into(),
            doc_title: "Round 26 Spec".into(),
            page_setup: WordPageSetup {
                columns: 2,
                column_line_between: true,
                column_space_twips: 720,
                column_widths_twips: vec![3600, 5040],
                ..Default::default()
            },
            comments: vec![
                WordComment {
                    id: 0,
                    author: "HMS Architect".into(),
                    date: "2026-12-05T07:00:00Z".into(),
                    text: "Initial review comment".into(),
                    block_index: 0,
                    para_id: "55F95FAA".into(),
                    parent_para_id: String::new(),
                    done: true,
                    ..Default::default()
                },
                WordComment {
                    id: 1,
                    author: "HMS QA".into(),
                    date: "2026-12-05T07:05:00Z".into(),
                    text: "Addressed in R26".into(),
                    block_index: 0,
                    para_id: "2A96F0F2".into(),
                    parent_para_id: "55F95FAA".into(),
                    done: true,
                    ..Default::default()
                },
            ],
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    runs: vec![
                        WordRun {
                            text: "Words: ".into(),
                            ..Default::default()
                        },
                        WordRun {
                            text: "12".into(),
                            doc_field: "NUMWORDS".into(),
                            ..Default::default()
                        },
                        WordRun {
                            text: " | Author: ".into(),
                            ..Default::default()
                        },
                        WordRun {
                            text: "HMS Architect".into(),
                            doc_field: "AUTHOR".into(),
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                }),
                WordBlock::Table(WordTable {
                    rows: vec![
                        vec![
                            WordTableCell {
                                text: "Dept".into(),
                                bold: true,
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "USD".into(),
                                bold: true,
                                ..Default::default()
                            },
                        ],
                        vec![
                            WordTableCell {
                                text: "Eng".into(),
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "25000".into(),
                                ..Default::default()
                            },
                        ],
                    ],
                    caption: "Q4 Revenue Table".into(),
                    description: "Summarizes Q4 actual vs target revenue in USD".into(),
                    ..Default::default()
                }),
            ],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        assert!(zf.by_name("word/commentsExtended.xml").is_ok());
        assert!(zf.by_name("word/people.xml").is_ok());
        let cex = read_zip_text(&mut zf, "word/commentsExtended.xml").unwrap();
        assert!(cex.contains(r#"w15:paraIdParent="55F95FAA""#));
        assert!(cex.contains(r#"w15:done="1""#));
        let ppl = read_zip_text(&mut zf, "word/people.xml").unwrap();
        assert!(ppl.contains(r#"w15:author="HMS Architect""#));
        assert!(ppl.contains(r#"w15:author="HMS QA""#));
        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(dxml.contains(
            r#"<w:tblDescription w:val="Summarizes Q4 actual vs target revenue in USD"/>"#
        ));
        assert!(dxml.contains(r#"w:equalWidth="0""#));
        assert!(dxml.contains(r#"<w:col w:w="3600""#));
        assert!(dxml.contains(r#"<w:fldSimple w:instr=" NUMWORDS \* MERGEFORMAT ">"#));
        assert!(dxml.contains(r#"<w:fldSimple w:instr=" AUTHOR \* MERGEFORMAT ">"#));

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(back.page_setup.column_widths_twips, vec![3600, 5040]);
        assert_eq!(back.comments.len(), 2);
        assert!(back.comments[0].done);
        assert_eq!(back.comments[1].parent_para_id, "55F95FAA");
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert!(p.runs.iter().any(|r| r.doc_field == "NUMWORDS"));
                assert!(p.runs.iter().any(|r| r.doc_field == "AUTHOR"));
            }
            _ => panic!("expected p0"),
        }
        match &back.blocks[1] {
            WordBlock::Table(t) => {
                assert_eq!(t.caption, "Q4 Revenue Table");
                assert_eq!(
                    t.description,
                    "Summarizes Q4 actual vs target revenue in USD"
                );
            }
            _ => panic!("expected table"),
        }
    }

    #[test]
    fn r27_comments_ids_extensible_snap_grid_fixed_table_and_textbox_roundtrip() {
        let doc = WordDocumentModel {
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    disable_grid_snap: true,
                    runs: vec![WordRun {
                        text: "No grid snap paragraph".into(),
                        ..Default::default()
                    }],
                    ..Default::default()
                }),
                WordBlock::Table(WordTable {
                    rows: vec![
                        vec![
                            WordTableCell {
                                text: "Col A".into(),
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "Col B".into(),
                                ..Default::default()
                            },
                        ],
                        vec![
                            WordTableCell {
                                text: "V1".into(),
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "V2".into(),
                                ..Default::default()
                            },
                        ],
                    ],
                    layout_fixed: true,
                    ..Default::default()
                }),
            ],
            comments: vec![WordComment {
                id: 0,
                author: "HMS Lead".into(),
                date: "2026-12-05T09:00:00Z".into(),
                text: "Track durableId".into(),
                block_index: 0,
                para_id: "55F90101".into(),
                durable_id: "7A1C0101".into(),
                done: true,
                ..Default::default()
            }],
            text_boxes: vec![WordTextBox {
                id: 1,
                name: "Callout Box 1".into(),
                text: "HMS-EDOC Floating Callout Box".into(),
                x_pt: 72.0,
                y_pt: 180.0,
                w_pt: 220.0,
                h_pt: 72.0,
                fill_color: "#EFF6FF".into(),
                border_color: "#185ABD".into(),
                block_index: 0,
            }],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        assert!(zf.by_name("word/commentsIds.xml").is_ok());
        assert!(zf.by_name("word/commentsExtensible.xml").is_ok());
        let cids = read_zip_text(&mut zf, "word/commentsIds.xml").unwrap();
        assert!(cids.contains(r#"w16cid:durableId="7A1C0101""#));
        let cext = read_zip_text(&mut zf, "word/commentsExtensible.xml").unwrap();
        assert!(cext.contains(r#"w16cex:durableId="7A1C0101""#));
        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(dxml.contains(r#"<w:snapToGrid w:val="0"/>"#));
        assert!(dxml.contains(r#"<w:tblLayout w:type="fixed"/>"#));
        assert!(dxml.contains("wps:wsp") && dxml.contains("HMS-EDOC Floating Callout Box"));

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(back.comments.len(), 1);
        assert_eq!(back.comments[0].durable_id, "7A1C0101");
        assert_eq!(back.text_boxes.len(), 1);
        assert_eq!(back.text_boxes[0].text, "HMS-EDOC Floating Callout Box");
        assert!((back.text_boxes[0].w_pt - 220.0).abs() < 0.5);
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert!(p.disable_grid_snap);
                let combined: String = p.runs.iter().map(|r| r.text.as_str()).collect();
                assert_eq!(combined, "No grid snap paragraph");
            }
            _ => panic!("expected p0"),
        }
        match &back.blocks[1] {
            WordBlock::Table(t) => assert!(t.layout_fixed),
            _ => panic!("expected table"),
        }
    }

    #[test]
    fn r28_word16_settings_checkbox_sdt_contextual_spacing_and_custom_xml_roundtrip() {
        let doc = WordDocumentModel {
            read_only_recommended: true,
            book_fold_printing: true,
            book_fold_sheets: 16,
            gutter_at_top: true,
            consecutive_hyphen_limit: 2,
            do_not_hyphenate_caps: true,
            update_fields_on_open: true,
            hide_spelling_errors: true,
            hide_grammar_errors: true,
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    contextual_spacing: true,
                    runs: vec![WordRun { text: "HMS R28 Contextual Spacing Paragraph".into(), ..Default::default() }],
                    ..Default::default()
                }),
                WordBlock::Paragraph(WordParagraph {
                    sdt_kind: "checkbox".into(),
                    sdt_alias: "Approve Release".into(),
                    sdt_tag: "r28_approve".into(),
                    sdt_checked: true,
                    ..Default::default()
                }),
            ],
            custom_xml_parts: vec![WordCustomXmlPart {
                item_id: "{7111E11F-BCD3-40EE-9CED-F00F3E1E1402}".into(),
                schema_uri: "http://hms.vn/schema/r28".into(),
                xml: r#"<hmsMetadata xmlns="http://hms.vn/schema/r28"><release>R28</release><owner>HMS Engineering</owner></hmsMetadata>"#.into(),
            }],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        assert!(zf.by_name("customXml/item1.xml").is_ok());
        assert!(zf.by_name("customXml/itemProps1.xml").is_ok());
        assert!(zf.by_name("customXml/_rels/item1.xml.rels").is_ok());
        let sxml = read_zip_text(&mut zf, "word/settings.xml").unwrap();
        assert!(sxml.contains(r#"<w:writeProtection w:recommended="1"/>"#));
        assert!(sxml.contains("<w:bookFoldPrinting/>"));
        assert!(sxml.contains(r#"<w:bookFoldPrintingSheets w:val="16"/>"#));
        assert!(sxml.contains("<w:gutterAtTop/>"));
        assert!(sxml.contains(r#"<w:consecutiveHyphenLimit w:val="2"/>"#));
        assert!(sxml.contains("<w:doNotHyphenateCaps/>"));
        assert!(sxml.contains(r#"<w:updateFields w:val="true"/>"#));
        assert!(sxml.contains("<w:hideSpellingErrors/>"));
        assert!(sxml.contains("<w:hideGrammaticalErrors/>"));
        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(dxml.contains("<w:contextualSpacing/>"));
        assert!(dxml.contains(r#"<w14:checkbox><w14:checked w14:val="1"/>"#));

        let back = read_docx_bytes(&bytes).unwrap();
        assert!(back.read_only_recommended);
        assert!(back.book_fold_printing);
        assert_eq!(back.book_fold_sheets, 16);
        assert!(back.gutter_at_top);
        assert_eq!(back.consecutive_hyphen_limit, 2);
        assert!(back.do_not_hyphenate_caps);
        assert!(back.update_fields_on_open);
        assert!(back.hide_spelling_errors);
        assert!(back.hide_grammar_errors);
        assert_eq!(back.custom_xml_parts.len(), 1);
        assert_eq!(
            back.custom_xml_parts[0].schema_uri,
            "http://hms.vn/schema/r28"
        );
        assert!(back.custom_xml_parts[0]
            .xml
            .contains("<release>R28</release>"));
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => assert!(p.contextual_spacing),
            _ => panic!("expected p0"),
        }
        match &back.blocks[1] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.sdt_kind, "checkbox");
                assert_eq!(p.sdt_alias, "Approve Release");
                assert_eq!(p.sdt_tag, "r28_approve");
                assert!(p.sdt_checked);
            }
            _ => panic!("expected checkbox sdt"),
        }
    }

    #[test]
    fn r29_word16_view_zoom_track_flags_fittext_floating_table_and_section_type_roundtrip() {
        let doc = WordDocumentModel {
            view_mode: "web".into(),
            zoom_percent: 125,
            zoom_fit: "bestFit".into(),
            do_not_track_moves: true,
            do_not_track_formatting: true,
            no_punctuation_kerning: true,
            char_spacing_control: "compressPunctuation".into(),
            page_setup: WordPageSetup {
                section_start_type: "continuous".into(),
                ..Default::default()
            },
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    text_alignment: "center".into(),
                    disable_kinsoku: true,
                    disable_overflow_punct: true,
                    runs: vec![
                        WordRun {
                            text: "HMS R29 FitText ".into(),
                            fit_text_twips: 1440,
                            ..Default::default()
                        },
                        WordRun {
                            text: "WebHiddenNote".into(),
                            web_hidden: true,
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                }),
                WordBlock::Table(WordTable {
                    wrap_around_text: true,
                    float_h_align: "center".into(),
                    float_v_offset_twips: 120,
                    rows: vec![
                        vec![
                            WordTableCell {
                                text: "ColA".into(),
                                bold: true,
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "ColB".into(),
                                bold: true,
                                ..Default::default()
                            },
                        ],
                        vec![
                            WordTableCell {
                                text: "1".into(),
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "2".into(),
                                ..Default::default()
                            },
                        ],
                    ],
                    ..Default::default()
                }),
            ],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let sxml = read_zip_text(&mut zf, "word/settings.xml").unwrap();
        assert!(sxml.contains(r#"<w:view w:val="web"/>"#));
        assert!(sxml.contains(r#"<w:zoom w:val="bestFit" w:percent="125"/>"#));
        assert!(sxml.contains("<w:doNotTrackMoves/>"));
        assert!(sxml.contains("<w:doNotTrackFormatting/>"));
        assert!(sxml.contains("<w:noPunctuationKerning/>"));
        assert!(sxml.contains(r#"<w:characterSpacingControl w:val="compressPunctuation"/>"#));
        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(dxml.contains(r#"<w:textAlignment w:val="center"/>"#));
        assert!(dxml.contains(r#"<w:kinsoku w:val="0"/>"#));
        assert!(dxml.contains(r#"<w:overflowPunct w:val="0"/>"#));
        assert!(dxml.contains(r#"<w:fitText w:val="1440""#));
        assert!(dxml.contains("<w:webHidden/>"));
        assert!(dxml.contains(r#"w:tblpXSpec="center" w:tblpY="120""#));
        assert!(dxml.contains(r#"<w:tblOverlap w:val="never"/>"#));
        assert!(dxml.contains(r#"<w:type w:val="continuous"/>"#));

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(back.view_mode, "web");
        assert_eq!(back.zoom_percent, 125);
        assert_eq!(back.zoom_fit, "bestFit");
        assert!(back.do_not_track_moves);
        assert!(back.do_not_track_formatting);
        assert!(back.no_punctuation_kerning);
        assert_eq!(back.char_spacing_control, "compressPunctuation");
        assert_eq!(back.page_setup.section_start_type, "continuous");
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert_eq!(p.text_alignment, "center");
                assert!(p.disable_kinsoku);
                assert!(p.disable_overflow_punct);
                assert_eq!(p.runs[0].fit_text_twips, 1440);
                assert!(p.runs[1].web_hidden);
            }
            _ => panic!("expected p0"),
        }
        match &back.blocks[1] {
            WordBlock::Table(t) => {
                assert!(t.wrap_around_text);
                assert_eq!(t.float_h_align, "center");
                assert_eq!(t.float_v_offset_twips, 120);
            }
            _ => panic!("expected table"),
        }
    }

    #[test]
    fn r30_word16_publishing_settings_rev_view_noproof_and_bidi_indented_table_roundtrip() {
        let doc = WordDocumentModel {
            do_not_display_page_boundaries: true,
            embed_truetype_fonts: true,
            save_subset_fonts: true,
            borders_do_not_surround_header: true,
            borders_do_not_surround_footer: true,
            rev_view_hide_ins_del: true,
            rev_view_hide_formatting: true,
            rev_view_hide_comments: false,
            decimal_symbol: ",".into(),
            list_separator: ";".into(),
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    runs: vec![
                        WordRun {
                            text: "HMS R30 NoProof".into(),
                            no_proof: true,
                            ..Default::default()
                        },
                        WordRun {
                            text: "2026".into(),
                            east_asian_combine_brackets: "round".into(),
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                }),
                WordBlock::Table(WordTable {
                    indent_twips: 720,
                    bidi_visual: true,
                    rows: vec![
                        vec![
                            WordTableCell {
                                text: "R30-1".into(),
                                bold: true,
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "R30-2".into(),
                                bold: true,
                                ..Default::default()
                            },
                        ],
                        vec![
                            WordTableCell {
                                text: "A".into(),
                                ..Default::default()
                            },
                            WordTableCell {
                                text: "B".into(),
                                ..Default::default()
                            },
                        ],
                    ],
                    ..Default::default()
                }),
            ],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let sxml = read_zip_text(&mut zf, "word/settings.xml").unwrap();
        assert!(sxml.contains("<w:doNotDisplayPageBoundaries/>"));
        assert!(sxml.contains("<w:embedTrueTypeFonts/>"));
        assert!(sxml.contains("<w:saveSubsetFonts/>"));
        assert!(sxml.contains("<w:bordersDoNotSurroundHeader/>"));
        assert!(sxml.contains("<w:bordersDoNotSurroundFooter/>"));
        assert!(sxml.contains(
            r#"<w:revisionView w:markup="1" w:comments="1" w:insDel="0" w:formatting="0"/>"#
        ));
        assert!(sxml.contains(r#"<w:decimalSymbol w:val=","/>"#));
        assert!(sxml.contains(r#"<w:listSeparator w:val=";"/>"#));
        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(dxml.contains("<w:noProof/>"));
        assert!(dxml.contains(r#"<w:eastAsianLayout w:combine="1" w:combineBrackets="round"/>"#));
        assert!(dxml.contains("<w:bidiVisual/>"));
        assert!(dxml.contains(r#"<w:tblInd w:w="720" w:type="dxa"/>"#));

        let back = read_docx_bytes(&bytes).unwrap();
        assert!(back.do_not_display_page_boundaries);
        assert!(back.embed_truetype_fonts);
        assert!(back.save_subset_fonts);
        assert!(back.borders_do_not_surround_header);
        assert!(back.borders_do_not_surround_footer);
        assert!(back.rev_view_hide_ins_del);
        assert!(back.rev_view_hide_formatting);
        assert!(!back.rev_view_hide_comments);
        assert_eq!(back.decimal_symbol, ",");
        assert_eq!(back.list_separator, ";");
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert!(p.runs[0].no_proof);
                assert_eq!(p.runs[1].east_asian_combine_brackets, "round");
            }
            _ => panic!("expected p0"),
        }
        match &back.blocks[1] {
            WordBlock::Table(t) => {
                assert_eq!(t.indent_twips, 720);
                assert!(t.bidi_visual);
            }
            _ => panic!("expected table"),
        }
    }

    #[test]
    fn r31_word16_privacy_print_section_cjk_wrap_and_cell_fit_roundtrip() {
        let doc = WordDocumentModel {
            remove_personal_information: true,
            remove_date_and_time: true,
            print_postscript_over_text: true,
            print_forms_data: true,
            do_not_auto_compress_pictures: true,
            page_setup: WordPageSetup {
                section_form_prot: true,
                suppress_endnotes: true,
                section_bidi: true,
                ..Default::default()
            },
            blocks: vec![
                WordBlock::Paragraph(WordParagraph {
                    disable_word_wrap: true,
                    disable_auto_space_de: true,
                    disable_auto_space_dn: true,
                    runs: vec![WordRun {
                        text: "HMS R31 Word16 CJK Wrap".into(),
                        ..Default::default()
                    }],
                    ..Default::default()
                }),
                WordBlock::Table(WordTable {
                    rows: vec![vec![
                        WordTableCell {
                            text: "NoWrapCell".into(),
                            no_wrap: true,
                            ..Default::default()
                        },
                        WordTableCell {
                            text: "FitTextCell".into(),
                            fit_text: true,
                            ..Default::default()
                        },
                    ]],
                    ..Default::default()
                }),
            ],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let sxml = read_zip_text(&mut zf, "word/settings.xml").unwrap();
        assert!(sxml.contains("<w:removePersonalInformation/>"));
        assert!(sxml.contains("<w:removeDateAndTime/>"));
        assert!(sxml.contains("<w:printPostScriptOverText/>"));
        assert!(sxml.contains("<w:printFormsData/>"));
        assert!(sxml.contains("<w:doNotAutoCompressPictures/>"));
        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(dxml.contains(r#"<w:wordWrap w:val="0"/>"#));
        assert!(dxml.contains(r#"<w:autoSpaceDE w:val="0"/>"#));
        assert!(dxml.contains(r#"<w:autoSpaceDN w:val="0"/>"#));
        assert!(dxml.contains("<w:noWrap/>"));
        assert!(dxml.contains("<w:tcFitText/>"));
        assert!(dxml.contains("<w:formProt/>"));
        assert!(dxml.contains("<w:noEndnote/>"));
        assert!(dxml.contains("<w:bidi/>"));

        let back = read_docx_bytes(&bytes).unwrap();
        assert!(back.remove_personal_information);
        assert!(back.remove_date_and_time);
        assert!(back.print_postscript_over_text);
        assert!(back.print_forms_data);
        assert!(back.do_not_auto_compress_pictures);
        assert!(back.page_setup.section_form_prot);
        assert!(back.page_setup.suppress_endnotes);
        assert!(back.page_setup.section_bidi);
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert!(p.disable_word_wrap);
                assert!(p.disable_auto_space_de);
                assert!(p.disable_auto_space_dn);
            }
            _ => panic!("expected p0"),
        }
        match &back.blocks[1] {
            WordBlock::Table(t) => {
                assert!(t.rows[0][0].no_wrap);
                assert!(!t.rows[0][0].fit_text);
                assert!(!t.rows[0][1].no_wrap);
                assert!(t.rows[0][1].fit_text);
            }
            _ => panic!("expected table"),
        }
    }

    #[test]
    fn r32_word16_grid_link_styles_two_on_one_proof_rtl_gutter_and_docgrid_roundtrip() {
        let doc = WordDocumentModel {
            link_styles: true,
            print_two_on_one: true,
            proof_spelling_clean: true,
            proof_grammar_clean: true,
            drawing_grid_h_twips: 120,
            drawing_grid_v_twips: 240,
            display_grid_h_every: 2,
            display_grid_v_every: 3,
            grid_origin_not_margin: true,
            page_setup: WordPageSetup {
                rtl_gutter: true,
                doc_grid_type: "linesAndChars".into(),
                doc_grid_line_pitch: 360,
                doc_grid_char_space: 4096,
                ..Default::default()
            },
            blocks: vec![WordBlock::Paragraph(WordParagraph {
                disable_adjust_right_ind: true,
                top_line_punct: true,
                runs: vec![WordRun {
                    text: "HMS R32 Word16 Grid & Proof".into(),
                    ..Default::default()
                }],
                ..Default::default()
            })],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let sxml = read_zip_text(&mut zf, "word/settings.xml").unwrap();
        assert!(sxml.contains(r#"<w:proofState w:spelling="clean" w:grammar="clean"/>"#));
        assert!(sxml.contains("<w:linkStyles/>"));
        assert!(sxml.contains(r#"<w:drawingGridHorizontalSpacing w:val="120"/>"#));
        assert!(sxml.contains(r#"<w:drawingGridVerticalSpacing w:val="240"/>"#));
        assert!(sxml.contains(r#"<w:displayHorizontalDrawingGridEvery w:val="2"/>"#));
        assert!(sxml.contains(r#"<w:displayVerticalDrawingGridEvery w:val="3"/>"#));
        assert!(sxml.contains("<w:doNotUseMarginsForDrawingGridOrigin/>"));
        assert!(sxml.contains("<w:printTwoOnOne/>"));

        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(dxml.contains("<w:topLinePunct/>"));
        assert!(dxml.contains(r#"<w:adjustRightInd w:val="0"/>"#));
        assert!(dxml.contains("<w:rtlGutter/>"));
        assert!(dxml.contains(
            r#"<w:docGrid w:type="linesAndChars" w:linePitch="360" w:charSpace="4096"/>"#
        ));

        let back = read_docx_bytes(&bytes).unwrap();
        assert!(back.link_styles);
        assert!(back.print_two_on_one);
        assert!(back.proof_spelling_clean);
        assert!(back.proof_grammar_clean);
        assert_eq!(back.drawing_grid_h_twips, 120);
        assert_eq!(back.drawing_grid_v_twips, 240);
        assert_eq!(back.display_grid_h_every, 2);
        assert_eq!(back.display_grid_v_every, 3);
        assert!(back.grid_origin_not_margin);
        assert!(back.page_setup.rtl_gutter);
        assert_eq!(back.page_setup.doc_grid_type, "linesAndChars");
        assert_eq!(back.page_setup.doc_grid_line_pitch, 360);
        assert_eq!(back.page_setup.doc_grid_char_space, 4096);
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert!(p.disable_adjust_right_ind);
                assert!(p.top_line_punct);
            }
            _ => panic!("expected p0"),
        }
    }

    #[test]
    fn r33_word16_underline_color_autospacing_bookfold_rev_embed_sys_grid_origin_and_kinsoku_roundtrip(
    ) {
        let doc = WordDocumentModel {
            embed_truetype_fonts: true,
            embed_system_fonts: true,
            book_fold_rev_printing: true,
            grid_origin_not_margin: true,
            drawing_grid_h_origin_twips: 720,
            drawing_grid_v_origin_twips: 1080,
            no_line_breaks_before: "([".into(),
            no_line_breaks_after: ")].,".into(),
            strict_first_and_last_chars: true,
            do_not_shade_form_data: true,
            blocks: vec![WordBlock::Paragraph(WordParagraph {
                space_before_auto: true,
                space_after_auto: true,
                runs: vec![WordRun {
                    text: "HMS R33 Red Underline & AutoSpacing".into(),
                    underline: true,
                    underline_style: "single".into(),
                    underline_color: "#FF0000".into(),
                    ..Default::default()
                }],
                ..Default::default()
            })],
            ..Default::default()
        };
        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let sxml = read_zip_text(&mut zf, "word/settings.xml").unwrap();
        assert!(sxml.contains("<w:embedTrueTypeFonts/><w:embedSystemFonts/>"));
        assert!(sxml.contains("<w:bookFoldRevPrinting/>"));
        assert!(sxml.contains(r#"<w:drawingGridHorizontalOrigin w:val="720"/>"#));
        assert!(sxml.contains(r#"<w:drawingGridVerticalOrigin w:val="1080"/>"#));
        assert!(sxml.contains("<w:doNotShadeFormData/>"));
        assert!(sxml.contains("<w:strictFirstAndLastChars/>"));
        assert!(sxml.contains(r#"<w:noLineBreaksBefore w:lang="ja-JP" w:val="(["/>"#));
        assert!(sxml.contains(r#"<w:noLineBreaksAfter w:lang="ja-JP" w:val=")].,"/>"#));

        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(dxml.contains(r#"<w:spacing w:beforeAutospacing="1" w:afterAutospacing="1"/>"#));
        assert!(dxml.contains(r#"<w:u w:val="single" w:color="FF0000"/>"#));

        let back = read_docx_bytes(&bytes).unwrap();
        assert!(back.embed_truetype_fonts);
        assert!(back.embed_system_fonts);
        assert!(back.book_fold_rev_printing);
        assert!(back.grid_origin_not_margin);
        assert_eq!(back.drawing_grid_h_origin_twips, 720);
        assert_eq!(back.drawing_grid_v_origin_twips, 1080);
        assert_eq!(back.no_line_breaks_before, "([");
        assert_eq!(back.no_line_breaks_after, ")].,");
        assert!(back.strict_first_and_last_chars);
        assert!(back.do_not_shade_form_data);
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert!(p.space_before_auto);
                assert!(p.space_after_auto);
                assert!(p.runs[0].underline);
                assert_eq!(p.runs[0].underline_color, "#FF0000");
            }
            _ => panic!("expected p0"),
        }
    }

    #[test]
    fn test_r34_word16_footnotes_endnotes_paper_tray_theme_lang_locks_and_run_effects_roundtrip() {
        let mut doc = WordDocumentModel {
            save_forms_data: true,
            footnote_pos: "beneathText".into(),
            footnote_num_fmt: "decimal".into(),
            footnote_num_start: 5,
            footnote_num_restart: "continuous".into(),
            endnote_pos: "sectEnd".into(),
            endnote_num_fmt: "upperRoman".into(),
            endnote_num_start: 3,
            endnote_num_restart: "eachSect".into(),
            theme_font_lang_latin: "en-US".into(),
            theme_font_lang_ea: "ja-JP".into(),
            theme_font_lang_bidi: "ar-SA".into(),
            style_lock_theme: true,
            style_lock_qf_set: true,
            do_not_include_subdocs_in_stats: true,
            ..Default::default()
        };
        doc.page_setup.paper_src_first_tray = 260;
        doc.page_setup.paper_src_other_tray = 261;
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            runs: vec![WordRun {
                text: "R34 Word16 Parity Run".into(),
                spec_vanish: true,
                text_anim_effect: "shimmer".into(),
                ..Default::default()
            }],
            ..Default::default()
        }));

        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let sxml = read_zip_text(&mut zf, "word/settings.xml").unwrap();
        assert!(sxml.contains("<w:saveFormsData/>"), "sxml={sxml}");
        assert!(sxml.contains(r#"<w:footnotePr><w:pos w:val="beneathText"/><w:numFmt w:val="decimal"/><w:numStart w:val="5"/><w:numRestart w:val="continuous"/></w:footnotePr>"#), "sxml={sxml}");
        assert!(sxml.contains(r#"<w:endnotePr><w:pos w:val="sectEnd"/><w:numFmt w:val="upperRoman"/><w:numStart w:val="3"/><w:numRestart w:val="eachSect"/></w:endnotePr>"#), "sxml={sxml}");
        assert!(
            sxml.contains(r#"<w:themeFontLang w:val="en-US" w:eastAsia="ja-JP" w:bidi="ar-SA"/>"#),
            "sxml={sxml}"
        );
        assert!(sxml.contains("<w:styleLockTheme/>"), "sxml={sxml}");
        assert!(sxml.contains("<w:styleLockQFSet/>"), "sxml={sxml}");
        assert!(
            sxml.contains("<w:doNotIncludeSubdocsInStats/>"),
            "sxml={sxml}"
        );

        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(
            dxml.contains(r#"<w:paperSrc w:first="260" w:other="261"/>"#),
            "dxml={dxml}"
        );
        assert!(dxml.contains("<w:specVanish/>"), "dxml={dxml}");
        assert!(
            dxml.contains(r#"<w:effect w:val="shimmer"/>"#),
            "dxml={dxml}"
        );

        let back = read_docx_bytes(&bytes).unwrap();
        assert!(back.save_forms_data);
        assert_eq!(back.footnote_pos, "beneathText");
        assert_eq!(back.footnote_num_fmt, "decimal");
        assert_eq!(back.footnote_num_start, 5);
        assert_eq!(back.footnote_num_restart, "continuous");
        assert_eq!(back.endnote_pos, "sectEnd");
        assert_eq!(back.endnote_num_fmt, "upperRoman");
        assert_eq!(back.endnote_num_start, 3);
        assert_eq!(back.endnote_num_restart, "eachSect");
        assert_eq!(back.theme_font_lang_latin, "en-US");
        assert_eq!(back.theme_font_lang_ea, "ja-JP");
        assert_eq!(back.theme_font_lang_bidi, "ar-SA");
        assert!(back.style_lock_theme);
        assert!(back.style_lock_qf_set);
        assert!(back.do_not_include_subdocs_in_stats);
        assert_eq!(back.page_setup.paper_src_first_tray, 260);
        assert_eq!(back.page_setup.paper_src_other_tray, 261);
        match &back.blocks[0] {
            WordBlock::Paragraph(p) => {
                assert!(p.runs[0].spec_vanish);
                assert_eq!(p.runs[0].text_anim_effect, "shimmer");
            }
            _ => panic!("expected p0"),
        }
    }

    #[test]
    fn test_r35_word16_app_props_compat_mode_forms_design_pgborders_and_line_num_roundtrip() {
        let mut doc = WordDocumentModel {
            doc_company: "HMS Technology Corp".into(),
            doc_manager: "Chief Architect".into(),
            doc_hyperlink_base: "https://hms.pro.vn/docs/".into(),
            compat_mode: 15,
            forms_design: true,
            align_borders_and_edges: true,
            always_show_placeholder_text: true,
            click_and_type_style: "Normal".into(),
            default_table_style: "TableGrid".into(),
            ..Default::default()
        };
        doc.page_setup.page_border_color = "#1E3A8A".into();
        doc.page_setup.page_border_sz = 16;
        doc.page_setup.page_border_offset_from = "text".into();
        doc.page_setup.page_border_z_order = "back".into();
        doc.page_setup.page_border_display = "firstPage".into();
        doc.page_setup.line_numbering = true;
        doc.page_setup.line_num_count_by = 2;
        doc.page_setup.line_num_start = 5;
        doc.page_setup.line_num_distance_twips = 360;
        doc.page_setup.line_num_restart = "continuous".into();
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            runs: vec![WordRun {
                text: "R35 Word16 Parity Body".into(),
                ..Default::default()
            }],
            ..Default::default()
        }));

        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();

        let axml = read_zip_text(&mut zf, "docProps/app.xml").unwrap();
        assert!(
            axml.contains("<Manager>Chief Architect</Manager>"),
            "axml={axml}"
        );
        assert!(
            axml.contains("<Company>HMS Technology Corp</Company>"),
            "axml={axml}"
        );
        assert!(
            axml.contains("<HyperlinkBase>https://hms.pro.vn/docs/</HyperlinkBase>"),
            "axml={axml}"
        );

        let sxml = read_zip_text(&mut zf, "word/settings.xml").unwrap();
        assert!(
            sxml.contains(r#"<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>"#),
            "sxml={sxml}"
        );
        assert!(sxml.contains("<w:formsDesign/>"), "sxml={sxml}");
        assert!(sxml.contains("<w:alignBordersAndEdges/>"), "sxml={sxml}");
        assert!(
            sxml.contains("<w:alwaysShowPlaceholderText/>"),
            "sxml={sxml}"
        );
        assert!(
            sxml.contains(r#"<w:clickAndTypeStyle w:val="Normal"/>"#),
            "sxml={sxml}"
        );
        assert!(
            sxml.contains(r#"<w:defaultTableStyle w:val="TableGrid"/>"#),
            "sxml={sxml}"
        );

        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(
            dxml.contains(
                r#"<w:pgBorders w:offsetFrom="text" w:zOrder="back" w:display="firstPage">"#
            ),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:lnNumType w:countBy="2" w:start="4" w:distance="360" w:restart="continuous"/>"#),
            "dxml={dxml}"
        );

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(back.doc_company, "HMS Technology Corp");
        assert_eq!(back.doc_manager, "Chief Architect");
        assert_eq!(back.doc_hyperlink_base, "https://hms.pro.vn/docs/");
        assert_eq!(back.compat_mode, 15);
        assert!(back.forms_design);
        assert!(back.align_borders_and_edges);
        assert!(back.always_show_placeholder_text);
        assert_eq!(back.click_and_type_style, "Normal");
        assert_eq!(back.default_table_style, "TableGrid");
        assert_eq!(back.page_setup.page_border_offset_from, "text");
        assert_eq!(back.page_setup.page_border_z_order, "back");
        assert_eq!(back.page_setup.page_border_display, "firstPage");
        assert!(back.page_setup.line_numbering);
        assert_eq!(back.page_setup.line_num_count_by, 2);
        assert_eq!(back.page_setup.line_num_start, 5);
        assert_eq!(back.page_setup.line_num_distance_twips, 360);
        assert_eq!(back.page_setup.line_num_restart, "continuous");
    }

    #[test]
    fn round36_word16_core_timestamps_protection_multitabs_opentype_pgborders_chap_sep_roundtrip() {
        let mut doc = WordDocumentModel {
            doc_title: "Round 36 Word Spec".into(),
            doc_author: "HMS Author".into(),
            doc_last_modified_by: "HMS Reviewer".into(),
            doc_revision: "9".into(),
            doc_created_utc: "2026-12-01T08:00:00Z".into(),
            doc_modified_utc: "2026-12-05T15:30:00Z".into(),
            doc_language: "vi-VN".into(),
            document_protection_edit: "comments".into(),
            ..Default::default()
        };
        doc.page_setup.page_border_color = "#185ABD".into();
        doc.page_setup.page_border_sz = 12;
        doc.page_setup.page_border_style = "double".into();
        doc.page_setup.page_border_space_top = 18;
        doc.page_setup.page_border_space_bottom = 20;
        doc.page_setup.page_border_space_left = 24;
        doc.page_setup.page_border_space_right = 24;
        doc.page_setup.page_number_start = 1;
        doc.page_setup.page_number_chap_style = 1;
        doc.page_setup.page_number_chap_sep = "period".into();

        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            tab_stops: vec![
                WordTabStop {
                    pos_twips: 2880,
                    align: "center".into(),
                    leader: "dot".into(),
                },
                WordTabStop {
                    pos_twips: 5760,
                    align: "decimal".into(),
                    leader: "hyphen".into(),
                },
                WordTabStop {
                    pos_twips: 8640,
                    align: "right".into(),
                    leader: "underscore".into(),
                },
            ],
            runs: vec![WordRun {
                text: "Item\tCenterCol\t123.45\tRightEnd".into(),
                ..Default::default()
            }],
            ..Default::default()
        }));
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            runs: vec![WordRun {
                text: "fi fl 0123456789 OpenType Pro".into(),
                font_family: "Calibri".into(),
                ligatures: "all".into(),
                num_form: "oldStyle".into(),
                num_spacing: "tabular".into(),
                stylistic_set: 1,
                ..Default::default()
            }],
            ..Default::default()
        }));

        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();

        let cxml = read_zip_text(&mut zf, "docProps/core.xml").unwrap();
        assert!(
            cxml.contains("<cp:lastModifiedBy>HMS Reviewer</cp:lastModifiedBy>"),
            "cxml={cxml}"
        );
        assert!(cxml.contains("<cp:revision>9</cp:revision>"), "cxml={cxml}");
        assert!(cxml.contains(r#"<dcterms:created xsi:type="dcterms:W3CDTF">2026-12-01T08:00:00Z</dcterms:created>"#), "cxml={cxml}");
        assert!(cxml.contains(r#"<dcterms:modified xsi:type="dcterms:W3CDTF">2026-12-05T15:30:00Z</dcterms:modified>"#), "cxml={cxml}");
        assert!(
            cxml.contains("<dc:language>vi-VN</dc:language>"),
            "cxml={cxml}"
        );

        let sxml = read_zip_text(&mut zf, "word/settings.xml").unwrap();
        assert!(
            sxml.contains(r#"<w:documentProtection w:edit="comments" w:enforcement="1"/>"#),
            "sxml={sxml}"
        );

        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(
            dxml.contains(r#"<w:tab w:val="center" w:leader="dot" w:pos="2880"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:tab w:val="decimal" w:leader="hyphen" w:pos="5760"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:tab w:val="right" w:leader="underscore" w:pos="8640"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w14:ligatures w14:val="all"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w14:numForm w14:val="oldStyle"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w14:numSpacing w14:val="tabular"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w14:stylisticSets><w14:styleSet w14:id="1"/></w14:stylisticSets>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:top w:val="double" w:sz="12" w:space="18" w:color="185ABD"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:bottom w:val="double" w:sz="12" w:space="20" w:color="185ABD"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:pgNumType w:start="1" w:chapStyle="1" w:chapSep="period"/>"#),
            "dxml={dxml}"
        );

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(back.doc_last_modified_by, "HMS Reviewer");
        assert_eq!(back.doc_revision, "9");
        assert_eq!(back.doc_created_utc, "2026-12-01T08:00:00Z");
        assert_eq!(back.doc_modified_utc, "2026-12-05T15:30:00Z");
        assert_eq!(back.doc_language, "vi-VN");
        assert_eq!(back.document_protection_edit, "comments");
        assert!(!back.read_only_protection);
        assert_eq!(back.page_setup.page_border_style, "double");
        assert_eq!(back.page_setup.page_border_space_top, 18);
        assert_eq!(back.page_setup.page_border_space_bottom, 20);
        assert_eq!(back.page_setup.page_number_chap_style, 1);
        assert_eq!(back.page_setup.page_number_chap_sep, "period");

        let WordBlock::Paragraph(p0) = &back.blocks[0] else {
            panic!("expected para 0");
        };
        assert_eq!(p0.tab_stops.len(), 3);
        assert_eq!(
            p0.tab_stops[0],
            WordTabStop {
                pos_twips: 2880,
                align: "center".into(),
                leader: "dot".into()
            }
        );
        assert_eq!(
            p0.tab_stops[1],
            WordTabStop {
                pos_twips: 5760,
                align: "decimal".into(),
                leader: "hyphen".into()
            }
        );
        assert_eq!(
            p0.tab_stops[2],
            WordTabStop {
                pos_twips: 8640,
                align: "right".into(),
                leader: "underscore".into()
            }
        );

        let WordBlock::Paragraph(p1) = &back.blocks[1] else {
            panic!("expected para 1");
        };
        let r0 = &p1.runs[0];
        assert_eq!(r0.ligatures, "all");
        assert_eq!(r0.num_form, "oldStyle");
        assert_eq!(r0.num_spacing, "tabular");
        assert_eq!(r0.stylistic_set, 1);
    }

    #[test]
    fn round37_word16_docvars_doctype_tcmar_pborder_shd_pattern_w14_effects_cs_roundtrip() {
        let mut doc = WordDocumentModel {
            doc_vars: vec![
                ("HMS_ContractId".into(), "CTR-2026-R37".into()),
                ("HMS_Department".into(), "Core Engineering".into()),
            ],
            document_type: "letter".into(),
            save_preview_picture: true,
            auto_format_override: true,
            summary_length: 25,
            do_not_validate_against_schema: true,
            save_xml_data_only: true,
            compat_mode: 15,
            ..Default::default()
        };

        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            border_color: "#185ABD".into(),
            border_style: "single".into(),
            border_between: true,
            border_bar: true,
            shading: "#EFF7FF".into(),
            shading_pattern: "pct15".into(),
            shading_pattern_color: "#185ABD".into(),
            runs: vec![WordRun {
                text: "HMS Word 16 w14 Glow + Outline + Shadow + CS".into(),
                font_family: "Calibri".into(),
                font_size_pt: 18.0,
                bold: true,
                glow_color: "#F59E0B".into(),
                glow_radius_pt: 8.0,
                text_outline_color: "#1E3A8A".into(),
                text_outline_pt: 1.25,
                text_shadow_w14: true,
                font_cs: "Arial".into(),
                bold_cs: true,
                italic_cs: true,
                ..Default::default()
            }],
            ..Default::default()
        }));

        doc.blocks.push(WordBlock::Table(WordTable {
            rows: vec![vec![
                WordTableCell {
                    text: "Padded Cell".into(),
                    bold: true,
                    margin_top_twips: 240,
                    margin_left_twips: 360,
                    margin_bottom_twips: 280,
                    margin_right_twips: 320,
                    ..Default::default()
                },
                WordTableCell {
                    text: "Standard Cell".into(),
                    ..Default::default()
                },
            ]],
            ..Default::default()
        }));

        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();

        let sxml = read_zip_text(&mut zf, "word/settings.xml").unwrap();
        assert!(
            sxml.contains(r#"<w:documentType w:val="letter"/>"#),
            "sxml={sxml}"
        );
        assert!(sxml.contains("<w:autoFormatOverride/>"), "sxml={sxml}");
        assert!(
            sxml.contains(r#"<w:summaryLength w:val="25"/>"#),
            "sxml={sxml}"
        );
        assert!(sxml.contains("<w:savePreviewPicture/>"), "sxml={sxml}");
        assert!(
            sxml.contains("<w:doNotValidateAgainstSchema/>"),
            "sxml={sxml}"
        );
        assert!(sxml.contains("<w:saveXmlDataOnly/>"), "sxml={sxml}");
        assert!(
            sxml.contains(r#"<w:docVars><w:docVar w:name="HMS_ContractId" w:val="CTR-2026-R37"/><w:docVar w:name="HMS_Department" w:val="Core Engineering"/></w:docVars>"#),
            "sxml={sxml}"
        );
        // Verify strict ECMA-376 settings order: compat before docVars
        assert!(sxml.find("</w:compat>").unwrap() < sxml.find("<w:docVars>").unwrap());

        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(
            dxml.contains(r#"<w:between w:val="single" w:sz="4" w:space="1" w:color="185ABD"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:bar w:val="single" w:sz="8" w:space="4" w:color="185ABD"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:shd w:val="pct15" w:color="185ABD" w:fill="EFF7FF"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Arial"/>"#),
            "dxml={dxml}"
        );
        assert!(dxml.contains("<w:bCs/>"), "dxml={dxml}");
        assert!(dxml.contains("<w:iCs/>"), "dxml={dxml}");
        assert!(
            dxml.contains(
                r#"<w14:glow w14:rad="101600"><w14:srgbClr w14:val="F59E0B"/></w14:glow>"#
            ),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w14:shadow w14:blurRad="63500""#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w14:textOutline w14:w="15875""#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:tcMar><w:top w:w="240" w:type="dxa"/><w:left w:w="360" w:type="dxa"/><w:bottom w:w="280" w:type="dxa"/><w:right w:w="320" w:type="dxa"/></w:tcMar>"#),
            "dxml={dxml}"
        );

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(back.doc_vars, doc.doc_vars);
        assert_eq!(back.document_type, "letter");
        assert!(back.save_preview_picture);
        assert!(back.auto_format_override);
        assert_eq!(back.summary_length, 25);
        assert!(back.do_not_validate_against_schema);
        assert!(back.save_xml_data_only);

        let WordBlock::Paragraph(p0) = &back.blocks[0] else {
            panic!("expected para 0");
        };
        assert!(p0.border_between);
        assert!(p0.border_bar);
        assert_eq!(p0.shading_pattern, "pct15");
        assert_eq!(p0.shading_pattern_color, "#185ABD");
        assert_eq!(p0.shading, "#EFF7FF");
        let r0 = &p0.runs[0];
        assert_eq!(r0.glow_color, "#F59E0B");
        assert!((r0.glow_radius_pt - 8.0).abs() < 0.05);
        assert_eq!(r0.text_outline_color, "#1E3A8A");
        assert!((r0.text_outline_pt - 1.25).abs() < 0.05);
        assert!(r0.text_shadow_w14);
        assert_eq!(r0.font_cs, "Arial");
        assert!(r0.bold_cs);
        assert!(r0.italic_cs);

        let WordBlock::Table(t0) = &back.blocks[1] else {
            panic!("expected table 1");
        };
        let c0 = &t0.rows[0][0];
        assert_eq!(c0.margin_top_twips, 240);
        assert_eq!(c0.margin_left_twips, 360);
        assert_eq!(c0.margin_bottom_twips, 280);
        assert_eq!(c0.margin_right_twips, 320);
    }

    #[test]
    fn round38_word16_template_rsids_band_sizes_cnf_pgborder_shadow_w14_reflection_textfill_cntxtalts_ea_roundtrip(
    ) {
        let mut doc = WordDocumentModel {
            attached_template: "https://hms.pro.vn/templates/HMS-Standard.dotx".into(),
            rsid_root: "006A2E35".into(),
            rsids: vec!["006A2E35".into(), "00AB3A8B".into()],
            active_writing_style_lang: "en-US".into(),
            compat_mode: 15,
            doc_vars: vec![("HMS_Release".into(), "R38".into())],
            page_setup: WordPageSetup {
                page_border_color: "#1E3A8A".into(),
                page_border_sz: 12,
                page_border_shadow: true,
                page_border_frame: true,
                ..Default::default()
            },
            ..Default::default()
        };
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            runs: vec![WordRun {
                text: "HMS R38 Gradient Reflection & Contextual Alts".into(),
                bold: true,
                font_family: "Calibri".into(),
                font_size_pt: 18.0,
                reflection: true,
                reflection_blur_pt: 0.5,
                reflection_distance_pt: 1.5,
                reflection_alpha_pct: 60,
                text_fill_gradient_start: "#185ABD".into(),
                text_fill_gradient_end: "#0D9488".into(),
                text_fill_gradient_angle_deg: 45.0,
                contextual_alternates: true,
                east_asian_vert: true,
                east_asian_combine: true,
                ..Default::default()
            }],
            ..Default::default()
        }));
        doc.blocks.push(WordBlock::Table(WordTable {
            header_row: true,
            style_row_band_size: 2,
            style_col_band_size: 3,
            hidden_rows: vec![1],
            row_cnf_styles: vec!["100000000000".into(), "000000100000".into()],
            rows: vec![
                vec![
                    WordTableCell {
                        text: "Metric".into(),
                        bold: true,
                        hide_mark: true,
                        cnf_style: "100000000000".into(),
                        ..Default::default()
                    },
                    WordTableCell {
                        text: "Value".into(),
                        bold: true,
                        ..Default::default()
                    },
                ],
                vec![
                    WordTableCell {
                        text: "HiddenAuditRow".into(),
                        ..Default::default()
                    },
                    WordTableCell {
                        text: "42".into(),
                        ..Default::default()
                    },
                ],
            ],
            ..Default::default()
        }));

        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();

        let sxml = read_zip_text(&mut zf, "word/settings.xml").unwrap();
        assert!(
            sxml.contains(r#"<w:attachedTemplate r:id="rId1"/>"#),
            "sxml={sxml}"
        );
        assert!(
            sxml.contains(r#"<w:activeWritingStyle w:lang="en-US""#),
            "sxml={sxml}"
        );
        assert!(
            sxml.contains(r#"<w:rsids><w:rsidRoot w:val="006A2E35"/><w:rsid w:val="006A2E35"/><w:rsid w:val="00AB3A8B"/></w:rsids>"#),
            "sxml={sxml}"
        );
        assert!(sxml.find("</w:compat>").unwrap() < sxml.find("<w:rsids>").unwrap());
        let srels = read_zip_text(&mut zf, "word/_rels/settings.xml.rels").unwrap();
        assert!(
            srels.contains("relationships/attachedTemplate"),
            "srels={srels}"
        );
        assert!(srels.contains("HMS-Standard.dotx"), "srels={srels}");

        let stxml = read_zip_text(&mut zf, "word/styles.xml").unwrap();
        assert!(
            stxml.contains(r#"w:styleId="HMSTableBand_R2_C3""#),
            "stxml={stxml}"
        );
        assert!(
            stxml.contains(r#"<w:tblStyleRowBandSize w:val="2"/>"#),
            "stxml={stxml}"
        );
        assert!(
            stxml.contains(r#"<w:tblStyleColBandSize w:val="3"/>"#),
            "stxml={stxml}"
        );
        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(
            dxml.contains(r#"<w:tblStyle w:val="HMSTableBand_R2_C3"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w14:reflection w14:blurRad="6350" w14:stA="60000""#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w14:textFill><w14:gradFill>"#),
            "dxml={dxml}"
        );
        assert!(dxml.contains(r#"<w14:cntxtAlts/>"#), "dxml={dxml}");
        assert!(
            dxml.contains(r#"<w:eastAsianLayout w:combine="1" w:vert="1"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:tblStyleRowBandSize w:val="2"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:tblStyleColBandSize w:val="3"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:cnfStyle w:val="100000000000"/>"#),
            "dxml={dxml}"
        );
        assert!(dxml.contains("<w:hidden/>"), "dxml={dxml}");
        assert!(dxml.contains("<w:hideMark/>"), "dxml={dxml}");
        assert!(dxml.contains(r#"w:shadow="1" w:frame="1""#), "dxml={dxml}");

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(back.attached_template, doc.attached_template);
        assert_eq!(back.rsid_root, "006A2E35");
        assert_eq!(
            back.rsids,
            vec!["006A2E35".to_string(), "00AB3A8B".to_string()]
        );
        assert_eq!(back.active_writing_style_lang, "en-US");
        assert!(back.page_setup.page_border_shadow);
        assert!(back.page_setup.page_border_frame);

        let WordBlock::Paragraph(p0) = &back.blocks[0] else {
            panic!("expected para 0");
        };
        let r0 = &p0.runs[0];
        assert!(r0.reflection);
        assert!((r0.reflection_blur_pt - 0.5).abs() < 0.05);
        assert!((r0.reflection_distance_pt - 1.5).abs() < 0.05);
        assert_eq!(r0.reflection_alpha_pct, 60);
        assert_eq!(r0.text_fill_gradient_start, "#185ABD");
        assert_eq!(r0.text_fill_gradient_end, "#0D9488");
        assert!((r0.text_fill_gradient_angle_deg - 45.0).abs() < 0.1);
        assert!(r0.contextual_alternates);
        assert!(r0.east_asian_vert);
        assert!(r0.east_asian_combine);

        let WordBlock::Table(t0) = &back.blocks[1] else {
            panic!("expected table 1");
        };
        assert_eq!(t0.style_row_band_size, 2);
        assert_eq!(t0.style_col_band_size, 3);
        assert_eq!(t0.hidden_rows, vec![1]);
        assert_eq!(
            t0.row_cnf_styles,
            vec!["100000000000".to_string(), "000000100000".to_string()]
        );
        assert!(t0.rows[0][0].hide_mark);
        assert_eq!(t0.rows[0][0].cnf_style, "100000000000");
    }

    #[test]
    fn round39_word16_tbl_style_pr_font_panose_mail_merge_ruby_perm_and_rstyle_roundtrip() {
        let mut doc = WordDocumentModel {
            attached_template: "https://hms.pro.vn/templates/HMS-Mail.dotx".to_string(),
            mail_merge_doc_type: "formLetters".to_string(),
            mail_merge_data_type: "spreadsheet".to_string(),
            mail_merge_query: "SELECT * FROM Recipients".to_string(),
            mail_merge_data_source: "https://hms.pro.vn/data/recipients.xlsx".to_string(),
            ..Default::default()
        };

        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            editable_region_group: "everyone".to_string(),
            runs: vec![WordRun {
                text: "漢字".to_string(),
                char_style_id: "HMSAccentChar".to_string(),
                ruby_text: "かんじ".to_string(),
                ruby_align: "distributeSpace".to_string(),
                ruby_hps: 12,
                font_size_pt: 14.0,
                ..Default::default()
            }],
            ..Default::default()
        }));

        doc.blocks.push(WordBlock::Table(WordTable {
            header_row: true,
            banded_rows: true,
            first_column: true,
            last_row: true,
            style_row_band_size: 1,
            style_header_fill_hex: "#185ABD".to_string(),
            style_band_fill_hex: "#E8F1FA".to_string(),
            style_last_row_fill_hex: "#F1F5F9".to_string(),
            style_first_col_bold: true,
            row_cnf_styles: vec!["100000000000".to_string(), "000000100000".to_string()],
            rows: vec![
                vec![
                    WordTableCell {
                        text: "Item".into(),
                        ..Default::default()
                    },
                    WordTableCell {
                        text: "Score".into(),
                        ..Default::default()
                    },
                ],
                vec![
                    WordTableCell {
                        text: "Alpha".into(),
                        ..Default::default()
                    },
                    WordTableCell {
                        text: "95".into(),
                        ..Default::default()
                    },
                ],
            ],
            ..Default::default()
        }));

        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();

        let ftxml = read_zip_text(&mut zf, "word/fontTable.xml").unwrap();
        assert!(
            ftxml.contains(r#"<w:panose1 w:val="020F0502020204030204"/>"#),
            "ftxml={ftxml}"
        );
        assert!(
            ftxml.contains(r#"<w:sig w:usb0="E0002EFF""#),
            "ftxml={ftxml}"
        );

        let stxml = read_zip_text(&mut zf, "word/styles.xml").unwrap();
        assert!(
            stxml.contains(r#"<w:tblStylePr w:type="firstRow">"#),
            "stxml={stxml}"
        );
        assert!(
            stxml.contains(r#"<w:tblStylePr w:type="band1Horz">"#),
            "stxml={stxml}"
        );
        assert!(
            stxml.contains(r#"<w:tblStylePr w:type="lastRow">"#),
            "stxml={stxml}"
        );
        assert!(
            stxml.contains(r#"<w:tblStylePr w:type="firstCol">"#),
            "stxml={stxml}"
        );
        assert!(
            stxml.contains(r#"w:type="character" w:styleId="HMSAccentChar""#),
            "stxml={stxml}"
        );

        let sxml = read_zip_text(&mut zf, "word/settings.xml").unwrap();
        assert!(sxml.contains(r#"<w:mailMerge><w:mainDocumentType w:val="formLetters"/><w:dataType w:val="spreadsheet"/><w:query w:val="SELECT * FROM Recipients"/><w:dataSource r:id="rId2"/></w:mailMerge>"#), "sxml={sxml}");
        let srels = read_zip_text(&mut zf, "word/_rels/settings.xml.rels").unwrap();
        assert!(
            srels.contains("relationships/mailMergeSource"),
            "srels={srels}"
        );

        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(
            dxml.contains(r#"<w:permStart w:id="550000001" w:edGrp="everyone"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:permEnd w:id="550000001"/>"#),
            "dxml={dxml}"
        );
        assert!(dxml.contains("<w:ruby><w:rubyPr>"), "dxml={dxml}");
        assert!(
            dxml.contains(r#"<w:rStyle w:val="HMSAccentChar"/>"#),
            "dxml={dxml}"
        );

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(back.mail_merge_doc_type, "formLetters");
        assert_eq!(back.mail_merge_data_type, "spreadsheet");
        assert_eq!(back.mail_merge_query, "SELECT * FROM Recipients");
        assert_eq!(
            back.mail_merge_data_source,
            "https://hms.pro.vn/data/recipients.xlsx"
        );

        let WordBlock::Paragraph(p0) = &back.blocks[0] else {
            panic!("expected para 0");
        };
        assert_eq!(p0.editable_region_group, "everyone");
        assert_eq!(p0.runs[0].text, "漢字");
        assert_eq!(p0.runs[0].char_style_id, "HMSAccentChar");
        assert_eq!(p0.runs[0].ruby_text, "かんじ");
        assert_eq!(p0.runs[0].ruby_align, "distributeSpace");
        assert_eq!(p0.runs[0].ruby_hps, 12);

        let WordBlock::Table(t0) = &back.blocks[1] else {
            panic!("expected table 1");
        };
        assert_eq!(t0.style_header_fill_hex, "#185ABD");
        assert_eq!(t0.style_band_fill_hex, "#E8F1FA");
        assert_eq!(t0.style_last_row_fill_hex, "#F1F5F9");
        assert!(t0.style_first_col_bold);
    }

    #[test]
    fn round40_word16_multi_section_xe_index_and_revision_meta_roundtrip() {
        let mut doc = WordDocumentModel::default();
        // Final section (Section 2) is Landscape; Section 1 ends at paragraph 0 (Portrait).
        doc.page_setup.landscape = true;
        doc.page_setup.width_twips = 15840;
        doc.page_setup.height_twips = 12240;
        doc.page_setup.section_start_type = "nextPage".to_string();

        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            section_break: "nextPage".to_string(),
            section_landscape: false,
            section_columns: 2,
            section_width_twips: 12240,
            section_height_twips: 15840,
            runs: vec![
                WordRun {
                    text: "Section 1 Portrait body with index entry ".to_string(),
                    index_entry_xe: "OOXML Parity:Multi-Section".to_string(),
                    ..Default::default()
                },
                WordRun {
                    text: "approved clause".to_string(),
                    revision: "ins".to_string(),
                    revision_author: "Nguyen Minh".to_string(),
                    revision_date: "2026-12-05T22:50:00Z".to_string(),
                    ..Default::default()
                },
            ],
            ..Default::default()
        }));
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            is_index: true,
            runs: vec![WordRun {
                text: "OOXML Parity, Multi-Section, 1".to_string(),
                ..Default::default()
            }],
            ..Default::default()
        }));

        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(
            dxml.contains(
                r#"<w:pPr><w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="12240" w:h="15840"/>"#
            ),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:cols w:num="2" w:space="720"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#" XE "OOXML Parity:Multi-Section" "#),
            "dxml={dxml}"
        );
        assert!(dxml.contains(r#" INDEX \c "2" \z "1033" "#), "dxml={dxml}");
        assert!(
            dxml.contains(r#"w:author="Nguyen Minh" w:date="2026-12-05T22:50:00Z""#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>"#),
            "dxml={dxml}"
        );

        let back = read_docx_bytes(&bytes).unwrap();
        assert!(back.page_setup.landscape);
        assert_eq!(back.page_setup.width_twips, 15840);
        assert_eq!(back.page_setup.height_twips, 12240);

        let WordBlock::Paragraph(p0) = &back.blocks[0] else {
            panic!("expected para 0");
        };
        assert_eq!(p0.section_break, "nextPage");
        assert!(!p0.section_landscape);
        assert_eq!(p0.section_columns, 2);
        assert_eq!(p0.section_width_twips, 12240);
        assert_eq!(p0.section_height_twips, 15840);
        assert_eq!(p0.runs[0].index_entry_xe, "OOXML Parity:Multi-Section");
        assert_eq!(p0.runs[1].revision, "ins");
        assert_eq!(p0.runs[1].revision_author, "Nguyen Minh");
        assert_eq!(p0.runs[1].revision_date, "2026-12-05T22:50:00Z");

        let WordBlock::Paragraph(p1) = &back.blocks[1] else {
            panic!("expected para 1");
        };
        assert!(p1.is_index);
    }

    #[test]
    fn round41_word16_sym_move_from_to_ptab_and_nobreak_hyphen_roundtrip() {
        let mut doc = WordDocumentModel::default();
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            runs: vec![
                WordRun {
                    text: "Approval Status: ".to_string(),
                    ..Default::default()
                },
                WordRun {
                    symbol_font: "Wingdings".to_string(),
                    symbol_char: "F0FC".to_string(),
                    ..Default::default()
                },
            ],
            ..Default::default()
        }));
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            runs: vec![
                WordRun {
                    text: "ISO".to_string(),
                    ..Default::default()
                },
                WordRun {
                    no_break_hyphen: true,
                    text: "27001 Compliance".to_string(),
                    ..Default::default()
                },
                WordRun {
                    ptab_alignment: "right".to_string(),
                    ptab_relative_to: "margin".to_string(),
                    ptab_leader: "dot".to_string(),
                    text: "Verified".to_string(),
                    ..Default::default()
                },
            ],
            ..Default::default()
        }));
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            runs: vec![WordRun {
                text: "Clause Alpha moved to appendix.".to_string(),
                revision: "moveFrom".to_string(),
                revision_author: "Nguyen Minh".to_string(),
                revision_date: "2026-12-06T00:15:00Z".to_string(),
                move_group_name: "move_r41_alpha".to_string(),
                ..Default::default()
            }],
            ..Default::default()
        }));
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            runs: vec![WordRun {
                text: "Clause Alpha moved to appendix.".to_string(),
                revision: "moveTo".to_string(),
                revision_author: "Nguyen Minh".to_string(),
                revision_date: "2026-12-06T00:15:00Z".to_string(),
                move_group_name: "move_r41_alpha".to_string(),
                ..Default::default()
            }],
            ..Default::default()
        }));

        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(
            dxml.contains(r#"<w:sym w:font="Wingdings" w:char="F0FC"/>"#),
            "dxml={dxml}"
        );
        assert!(dxml.contains("<w:noBreakHyphen/>"), "dxml={dxml}");
        assert!(
            dxml.contains(r#"<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="dot"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:moveFromRangeStart w:id="#)
                && dxml.contains(r#"w:name="move_r41_alpha""#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains("<w:moveFrom ") && dxml.contains("<w:moveFromRangeEnd "),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains("<w:moveToRangeStart ")
                && dxml.contains("<w:moveTo ")
                && dxml.contains("<w:moveToRangeEnd "),
            "dxml={dxml}"
        );

        let back = read_docx_bytes(&bytes).unwrap();
        let WordBlock::Paragraph(p0) = &back.blocks[0] else {
            panic!("p0");
        };
        assert_eq!(p0.runs[1].symbol_font, "Wingdings");
        assert_eq!(p0.runs[1].symbol_char, "F0FC");

        let WordBlock::Paragraph(p1) = &back.blocks[1] else {
            panic!("p1");
        };
        assert!(p1.runs[1].no_break_hyphen);
        assert_eq!(p1.runs[2].ptab_alignment, "right");
        assert_eq!(p1.runs[2].ptab_leader, "dot");

        let WordBlock::Paragraph(p2) = &back.blocks[2] else {
            panic!("p2");
        };
        assert_eq!(p2.runs[0].revision, "moveFrom");
        assert_eq!(p2.runs[0].move_group_name, "move_r41_alpha");
        let WordBlock::Paragraph(p3) = &back.blocks[3] else {
            panic!("p3");
        };
        assert_eq!(p3.runs[0].revision, "moveTo");
        assert_eq!(p3.runs[0].move_group_name, "move_r41_alpha");
    }

    #[test]
    fn round42_word16_form_fields_breaks_soft_hyphen_and_rpr_change_roundtrip() {
        let mut doc = WordDocumentModel::default();
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            runs: vec![
                WordRun {
                    text: "Applicant: ".to_string(),
                    ..Default::default()
                },
                WordRun {
                    text: "Nguyen Minh".to_string(),
                    form_field_type: "text".to_string(),
                    form_field_name: "ApplicantName".to_string(),
                    form_field_default: "Nguyen Minh".to_string(),
                    ..Default::default()
                },
            ],
            ..Default::default()
        }));
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            runs: vec![
                WordRun {
                    text: "Approved: ".to_string(),
                    ..Default::default()
                },
                WordRun {
                    form_field_type: "checkbox".to_string(),
                    form_field_name: "ApprovedFlag".to_string(),
                    form_field_checked: true,
                    ..Default::default()
                },
                WordRun {
                    text: " Dept: ".to_string(),
                    ..Default::default()
                },
                WordRun {
                    form_field_type: "dropdown".to_string(),
                    form_field_name: "DeptSelect".to_string(),
                    form_field_default: "1".to_string(),
                    form_field_options: vec![
                        "Engineering".to_string(),
                        "Finance".to_string(),
                        "Operations".to_string(),
                    ],
                    ..Default::default()
                },
            ],
            ..Default::default()
        }));
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            runs: vec![
                WordRun {
                    text: "Inter".to_string(),
                    ..Default::default()
                },
                WordRun {
                    soft_hyphen: true,
                    text: "nationalization".to_string(),
                    ..Default::default()
                },
                WordRun {
                    break_type: "column".to_string(),
                    ..Default::default()
                },
                WordRun {
                    text: "Col 2".to_string(),
                    ..Default::default()
                },
                WordRun {
                    break_type: "textWrapping_all".to_string(),
                    ..Default::default()
                },
            ],
            ..Default::default()
        }));
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            runs: vec![WordRun {
                text: "Formatted Clause".to_string(),
                bold: true,
                italic: true,
                rpr_change_author: "HMS Reviewer".to_string(),
                rpr_change_date: "2026-12-06T01:20:00Z".to_string(),
                ..Default::default()
            }],
            ..Default::default()
        }));

        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(dxml.contains("<w:ffData>"), "dxml={dxml}");
        assert!(
            dxml.contains(r#"<w:textInput><w:default w:val="Nguyen Minh"/></w:textInput>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(
                "<w:checkBox><w:sizeAuto/><w:default w:val=\"0\"/><w:checked/></w:checkBox>"
            ),
            "dxml={dxml}"
        );
        assert!(dxml.contains(r#"<w:ddList><w:result w:val="1"/><w:listEntry w:val="Engineering"/><w:listEntry w:val="Finance"/><w:listEntry w:val="Operations"/></w:ddList>"#), "dxml={dxml}");
        assert!(dxml.contains("<w:softHyphen/>"), "dxml={dxml}");
        assert!(dxml.contains(r#"<w:br w:type="column"/>"#), "dxml={dxml}");
        assert!(
            dxml.contains(r#"<w:br w:type="textWrapping" w:clear="all"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:rPrChange w:id="#) && dxml.contains(r#"w:author="HMS Reviewer""#),
            "dxml={dxml}"
        );

        let back = read_docx_bytes(&bytes).unwrap();
        let WordBlock::Paragraph(p0) = &back.blocks[0] else {
            panic!("p0");
        };
        assert_eq!(p0.runs[1].form_field_type, "text");
        assert_eq!(p0.runs[1].form_field_name, "ApplicantName");
        assert_eq!(p0.runs[1].form_field_default, "Nguyen Minh");

        let WordBlock::Paragraph(p1) = &back.blocks[1] else {
            panic!("p1");
        };
        assert_eq!(p1.runs[1].form_field_type, "checkbox");
        assert_eq!(p1.runs[1].form_field_name, "ApprovedFlag");
        assert!(p1.runs[1].form_field_checked);
        assert_eq!(p1.runs[3].form_field_type, "dropdown");
        assert_eq!(p1.runs[3].form_field_name, "DeptSelect");
        assert_eq!(p1.runs[3].form_field_default, "1");
        assert_eq!(
            p1.runs[3].form_field_options,
            vec!["Engineering", "Finance", "Operations"]
        );

        let WordBlock::Paragraph(p2) = &back.blocks[2] else {
            panic!("p2");
        };
        assert!(p2.runs[1].soft_hyphen);
        assert_eq!(p2.runs[2].break_type, "column");
        assert_eq!(p2.runs[4].break_type, "textWrapping_all");

        let WordBlock::Paragraph(p3) = &back.blocks[3] else {
            panic!("p3");
        };
        assert!(p3.runs[0].bold && p3.runs[0].italic);
        assert_eq!(p3.runs[0].rpr_change_author, "HMS Reviewer");
        assert_eq!(p3.runs[0].rpr_change_date, "2026-12-06T01:20:00Z");
    }

    #[test]
    fn round43_word16_prop_revisions_combobox_and_data_binding_roundtrip() {
        let mut doc = WordDocumentModel::default();
        let store_id = "{E43A10B2-4F55-4901-8C12-900000000043}".to_string();
        doc.custom_xml_parts.push(WordCustomXmlPart {
            item_id: store_id.clone(),
            schema_uri: "urn:hms:r43".to_string(),
            xml:
                r#"<hmsMeta xmlns="urn:hms:r43"><projectCode>HMS-R43-ALPHA</projectCode></hmsMeta>"#
                    .to_string(),
        });
        doc.page_setup.sect_pr_change_author = "HMS Section Reviewer".to_string();
        doc.page_setup.sect_pr_change_date = "2026-12-06T02:30:00Z".to_string();

        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            sdt_kind: "combobox".to_string(),
            sdt_alias: "StatusCombo".to_string(),
            sdt_tag: "r43_combo".to_string(),
            sdt_items: vec![
                "Draft".to_string(),
                "Approved".to_string(),
                "Released".to_string(),
            ],
            runs: vec![WordRun {
                text: "Approved".to_string(),
                ..Default::default()
            }],
            ..Default::default()
        }));

        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            sdt_kind: "text".to_string(),
            sdt_alias: "ProjectCode".to_string(),
            sdt_tag: "r43_proj_code".to_string(),
            sdt_binding_prefix: "xmlns:ns0='urn:hms:r43'".to_string(),
            sdt_binding_xpath: "/ns0:hmsMeta[1]/ns0:projectCode[1]".to_string(),
            sdt_binding_store_id: store_id.clone(),
            runs: vec![WordRun {
                text: "HMS-R43-ALPHA".to_string(),
                ..Default::default()
            }],
            ..Default::default()
        }));

        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            align: "center".to_string(),
            space_before_twips: 240,
            ppr_change_author: "HMS Para Reviewer".to_string(),
            ppr_change_date: "2026-12-06T02:31:00Z".to_string(),
            runs: vec![WordRun {
                text: "Tracked Paragraph Property".to_string(),
                ..Default::default()
            }],
            ..Default::default()
        }));

        doc.blocks.push(WordBlock::Table(WordTable {
            tbl_pr_change_author: "HMS Table Reviewer".to_string(),
            tbl_pr_change_date: "2026-12-06T02:32:00Z".to_string(),
            rows: vec![vec![
                WordTableCell {
                    text: "Metric".to_string(),
                    shading: "#D0E0EF".to_string(),
                    tc_pr_change_author: "HMS Cell Reviewer".to_string(),
                    tc_pr_change_date: "2026-12-06T02:33:00Z".to_string(),
                    ..Default::default()
                },
                WordTableCell {
                    text: "4.2 ms".to_string(),
                    ..Default::default()
                },
            ]],
            ..Default::default()
        }));

        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(dxml.contains("<w:comboBox>"), "dxml={dxml}");
        assert!(dxml.contains(r#"<w:dataBinding w:prefixMappings="xmlns:ns0='urn:hms:r43'" w:xpath="/ns0:hmsMeta[1]/ns0:projectCode[1]" w:storeItemID="{E43A10B2-4F55-4901-8C12-900000000043}"/>"#), "dxml={dxml}");
        assert!(
            dxml.contains(r#"<w:pPrChange w:id="#)
                && dxml.contains(r#"w:author="HMS Para Reviewer""#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:tblPrChange w:id="#)
                && dxml.contains(r#"w:author="HMS Table Reviewer""#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:tcPrChange w:id="#)
                && dxml.contains(r#"w:author="HMS Cell Reviewer""#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w:sectPrChange w:id="#)
                && dxml.contains(r#"w:author="HMS Section Reviewer""#),
            "dxml={dxml}"
        );

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(
            back.page_setup.sect_pr_change_author,
            "HMS Section Reviewer"
        );
        assert_eq!(back.page_setup.sect_pr_change_date, "2026-12-06T02:30:00Z");

        let WordBlock::Paragraph(p0) = &back.blocks[0] else {
            panic!("p0");
        };
        assert_eq!(p0.sdt_kind, "combobox");
        assert_eq!(p0.sdt_alias, "StatusCombo");
        assert_eq!(p0.sdt_items, vec!["Draft", "Approved", "Released"]);

        let WordBlock::Paragraph(p1) = &back.blocks[1] else {
            panic!("p1");
        };
        assert_eq!(p1.sdt_kind, "text");
        assert_eq!(p1.sdt_binding_xpath, "/ns0:hmsMeta[1]/ns0:projectCode[1]");
        assert_eq!(p1.sdt_binding_prefix, "xmlns:ns0='urn:hms:r43'");
        assert_eq!(p1.sdt_binding_store_id, store_id);

        let WordBlock::Paragraph(p2) = &back.blocks[2] else {
            panic!("p2");
        };
        assert_eq!(p2.align, "center");
        assert_eq!(p2.ppr_change_author, "HMS Para Reviewer");
        assert_eq!(p2.ppr_change_date, "2026-12-06T02:31:00Z");

        let WordBlock::Table(t0) = &back.blocks[3] else {
            panic!("t0");
        };
        assert_eq!(t0.tbl_pr_change_author, "HMS Table Reviewer");
        assert_eq!(t0.rows[0][0].shading, "#D0E0EF");
        assert_eq!(t0.rows[0][0].tc_pr_change_author, "HMS Cell Reviewer");
    }

    #[test]
    fn round44_locked_placeholder_sdt_row_grid_revisions_and_glossary_roundtrip() {
        let mut doc = WordDocumentModel {
            track_changes: true,
            ..Default::default()
        };
        doc.glossary_entries.push(WordGlossaryEntry {
            name: "ExecSummaryPlcHdr".to_string(),
            category: "General".to_string(),
            gallery: "placeholder".to_string(),
            text: "Type executive summary here...".to_string(),
            guid: "{2581FC18-8698-4632-9000-F16334150044}".to_string(),
        });
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            sdt_kind: "richtext".to_string(),
            sdt_alias: "Executive Summary Box".to_string(),
            sdt_tag: "exec_summary_locked".to_string(),
            sdt_lock: "sdtContentLocked".to_string(),
            sdt_placeholder_doc_part: "ExecSummaryPlcHdr".to_string(),
            sdt_showing_placeholder: true,
            sdt_color: "#185ABD".to_string(),
            sdt_appearance: "tags".to_string(),
            runs: vec![WordRun {
                text: "Type executive summary here...".to_string(),
                ..Default::default()
            }],
            ..Default::default()
        }));
        doc.blocks.push(WordBlock::Table(WordTable {
            header_row: true,
            layout_fixed: true,
            col_widths_twips: vec![3600, 4680],
            tbl_grid_change_widths_twips: vec![4140, 4140],
            tbl_pr_change_author: "HMS R44 Reviewer".to_string(),
            tbl_pr_change_date: "2026-12-06T07:00:00Z".to_string(),
            row_revisions: vec![
                WordTableRowRevision {
                    row_index: 0,
                    kind: "trPrChange".to_string(),
                    author: "HMS R44 Reviewer".to_string(),
                    date: "2026-12-06T07:01:00Z".to_string(),
                },
                WordTableRowRevision {
                    row_index: 2,
                    kind: "ins".to_string(),
                    author: "HMS R44 Reviewer".to_string(),
                    date: "2026-12-06T07:02:00Z".to_string(),
                },
            ],
            rows: vec![
                vec![
                    WordTableCell {
                        text: "Metric".to_string(),
                        bold: true,
                        ..Default::default()
                    },
                    WordTableCell {
                        text: "Value".to_string(),
                        bold: true,
                        ..Default::default()
                    },
                ],
                vec![
                    WordTableCell {
                        text: "Latency".to_string(),
                        ..Default::default()
                    },
                    WordTableCell {
                        text: "12ms".to_string(),
                        ..Default::default()
                    },
                ],
                vec![
                    WordTableCell {
                        text: "Throughput".to_string(),
                        ..Default::default()
                    },
                    WordTableCell {
                        text: "98k/s".to_string(),
                        ..Default::default()
                    },
                ],
            ],
            ..Default::default()
        }));

        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        assert!(zf.by_name("word/glossary/document.xml").is_ok());
        assert!(zf.by_name("word/glossary/_rels/document.xml.rels").is_ok());
        assert!(zf.by_name("word/glossary/styles.xml").is_ok());
        assert!(zf.by_name("word/glossary/settings.xml").is_ok());
        assert!(zf.by_name("word/glossary/webSettings.xml").is_ok());
        assert!(zf.by_name("word/glossary/fontTable.xml").is_ok());
        assert!(zf.by_name("word/people.xml").is_ok());
        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(
            dxml.contains(r#"<w:lock w:val="sdtContentLocked"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(
                r#"<w:placeholder><w:docPart w:val="ExecSummaryPlcHdr"/></w:placeholder>"#
            ),
            "dxml={dxml}"
        );
        assert!(dxml.contains("<w:showingPlcHdr/>"), "dxml={dxml}");
        assert!(
            dxml.contains(r#"<w15:color w:val="185ABD"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w15:appearance w15:val="tags"/>"#),
            "dxml={dxml}"
        );
        assert!(dxml.contains("<w:richText/>"), "dxml={dxml}");
        assert!(dxml.contains("<w:tblGridChange "), "dxml={dxml}");
        assert!(dxml.contains("<w:trPrChange "), "dxml={dxml}");
        assert!(dxml.contains(r#"<w:trPr><w:ins w:id="#), "dxml={dxml}");

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(back.glossary_entries.len(), 1);
        assert_eq!(back.glossary_entries[0].name, "ExecSummaryPlcHdr");
        assert_eq!(back.glossary_entries[0].gallery, "placeholder");
        assert_eq!(
            back.glossary_entries[0].text,
            "Type executive summary here..."
        );

        let WordBlock::Paragraph(p0) = &back.blocks[0] else {
            panic!("p0");
        };
        assert_eq!(p0.sdt_kind, "richtext");
        assert_eq!(p0.sdt_lock, "sdtContentLocked");
        assert_eq!(p0.sdt_placeholder_doc_part, "ExecSummaryPlcHdr");
        assert!(p0.sdt_showing_placeholder);
        assert_eq!(p0.sdt_color, "#185ABD");
        assert_eq!(p0.sdt_appearance, "tags");

        let WordBlock::Table(t0) = &back.blocks[1] else {
            panic!("t0");
        };
        assert_eq!(t0.col_widths_twips, vec![3600, 4680]);
        assert_eq!(t0.tbl_grid_change_widths_twips, vec![4140, 4140]);
        assert_eq!(t0.row_revisions.len(), 2);
        assert_eq!(t0.row_revisions[0].row_index, 0);
        assert_eq!(t0.row_revisions[0].kind, "trPrChange");
        assert_eq!(t0.row_revisions[1].row_index, 2);
        assert_eq!(t0.row_revisions[1].kind, "ins");
    }

    #[test]
    fn round45_repeating_section_collapsed_picture_citation_and_numbering_change_roundtrip() {
        let mut doc = WordDocumentModel {
            track_changes: true,
            ..Default::default()
        };
        // Minimal 1x1 PNG for Picture SDT
        doc.media.insert(
            "r45_pic.png".to_string(),
            B64.encode([
                0x89u8, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49,
                0x48, 0x44, 0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x02, 0x00,
                0x00, 0x00, 0x90, 0x77, 0x53, 0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41, 0x54,
                0x08, 0xD7, 0x63, 0x28, 0x58, 0xB8, 0x00, 0x00, 0x01, 0x35, 0x00, 0xD3, 0x1C, 0x07,
                0x38, 0xEA, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
            ]),
        );
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            style_id: "Heading1".to_string(),
            collapsed: true,
            runs: vec![WordRun {
                text: "1. Collapsible Executive Overview".to_string(),
                bold: true,
                ..Default::default()
            }],
            ..Default::default()
        }));
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            sdt_kind: "repeating_section".to_string(),
            sdt_alias: "Project Milestones".to_string(),
            sdt_tag: "milestones_rep".to_string(),
            sdt_repeating_section_title: "Milestone Item".to_string(),
            sdt_repeating_disallow_insert_delete: true,
            sdt_repeating_items: vec![
                "Phase 1: Architecture Sign-off".to_string(),
                "Phase 2: Beta Release".to_string(),
                "Phase 3: Global Launch".to_string(),
            ],
            ..Default::default()
        }));
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            sdt_kind: "picture".to_string(),
            sdt_alias: "Cover Diagram".to_string(),
            sdt_tag: "cover_pic_sdt".to_string(),
            runs: vec![WordRun {
                image_name: "r45_pic.png".to_string(),
                image_width_px: 96,
                image_height_px: 72,
                ..Default::default()
            }],
            ..Default::default()
        }));
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            sdt_kind: "citation".to_string(),
            sdt_alias: "ISO Reference".to_string(),
            sdt_tag: "cit_iso".to_string(),
            runs: vec![WordRun {
                text: "(HMS Engineering, 2026)".to_string(),
                ..Default::default()
            }],
            ..Default::default()
        }));
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            sdt_kind: "bibliography".to_string(),
            sdt_alias: "References".to_string(),
            sdt_tag: "bib_refs".to_string(),
            runs: vec![WordRun {
                text: "HMS Engineering (2026). OOXML Interop Spec.".to_string(),
                ..Default::default()
            }],
            ..Default::default()
        }));
        doc.blocks.push(WordBlock::Paragraph(WordParagraph {
            list_kind: "numbered".to_string(),
            list_level: 0,
            numbering_change_author: "HMS R45 Reviewer".to_string(),
            numbering_change_date: "2026-12-06T09:30:00Z".to_string(),
            numbering_change_original: "%1:1:0:.".to_string(),
            runs: vec![WordRun {
                text: "Renumbered audit requirement".to_string(),
                ..Default::default()
            }],
            ..Default::default()
        }));

        let bytes = write_docx_bytes(&doc, false).unwrap();
        let mut zf = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let styles = read_zip_text(&mut zf, "word/styles.xml").unwrap();
        assert!(styles.contains(r#"w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr>"#));
        let dxml = read_zip_text(&mut zf, "word/document.xml").unwrap();
        assert!(dxml.contains("<w15:collapsed/>"), "dxml={dxml}");
        assert!(dxml.contains("<w15:repeatingSection>"), "dxml={dxml}");
        assert!(
            dxml.contains(r#"<w15:sectionTitle w:val="Milestone Item"/>"#),
            "dxml={dxml}"
        );
        assert!(
            dxml.contains(r#"<w15:doNotAllowInsertDeleteSection w:val="1"/>"#),
            "dxml={dxml}"
        );
        assert!(dxml.contains("<w15:repeatingSectionItem/>"), "dxml={dxml}");
        assert!(dxml.contains("<w:picture/>"), "dxml={dxml}");
        assert!(dxml.contains("<w:citation/>"), "dxml={dxml}");
        assert!(dxml.contains("<w:bibliography/>"), "dxml={dxml}");
        assert!(dxml.contains(r#"<w:numberingChange "#), "dxml={dxml}");
        assert!(dxml.contains(r#"w:original="%1:1:0:.""#), "dxml={dxml}");
        assert!(zf.by_name("word/people.xml").is_ok());

        let back = read_docx_bytes(&bytes).unwrap();
        assert_eq!(back.blocks.len(), 6);
        let WordBlock::Paragraph(p0) = &back.blocks[0] else {
            panic!("p0");
        };
        assert!(p0.collapsed);
        let WordBlock::Paragraph(p1) = &back.blocks[1] else {
            panic!("p1");
        };
        assert_eq!(p1.sdt_kind, "repeating_section");
        assert_eq!(p1.sdt_repeating_section_title, "Milestone Item");
        assert!(p1.sdt_repeating_disallow_insert_delete);
        assert_eq!(p1.sdt_repeating_items.len(), 3);
        assert_eq!(p1.sdt_repeating_items[0], "Phase 1: Architecture Sign-off");
        assert_eq!(p1.sdt_repeating_items[2], "Phase 3: Global Launch");
        let WordBlock::Paragraph(p2) = &back.blocks[2] else {
            panic!("p2");
        };
        assert_eq!(p2.sdt_kind, "picture");
        assert_eq!(p2.runs[0].image_name, "r45_pic.png");
        let WordBlock::Paragraph(p3) = &back.blocks[3] else {
            panic!("p3");
        };
        assert_eq!(p3.sdt_kind, "citation");
        let WordBlock::Paragraph(p4) = &back.blocks[4] else {
            panic!("p4");
        };
        assert_eq!(p4.sdt_kind, "bibliography");
        let WordBlock::Paragraph(p5) = &back.blocks[5] else {
            panic!("p5");
        };
        assert_eq!(p5.numbering_change_author, "HMS R45 Reviewer");
        assert_eq!(p5.numbering_change_original, "%1:1:0:.");
    }
}
