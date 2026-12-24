pub mod debugger;
pub mod ovba;
pub mod sandbox;

use serde::{Deserialize, Serialize};

use crate::grid::GridError;

pub use debugger::{VbaDebugFrameInfo, VbaDebugSnapshot, VbaDebugVarInfo};
pub use ovba::{
    compress_ovba_container, decompress_ovba_container, extract_vba_procedures,
    parse_vba_project_bin, separate_vb_attributes,
};
pub use sandbox::{
    compile_vba_project, eval_compiled_vba_udf_opts, eval_vba_udf, eval_vba_udf_opts,
    run_vba_macro, run_vba_module_proc, run_vba_module_proc_ex, run_vba_module_proc_with_meta,
    CompiledVbaProject, VbaExternalComFn, VbaExternalComRequest, VbaExternalComResult,
    VbaFormCtrlMeta, VbaInputBoxFn, VbaMacroRunResult, VbaModuleProcOutcome, VbaWorkbookHost,
    MAX_VBA_CALL_DEPTH, MAX_VBA_LOOP_ITERS,
};

pub const HMS_VBA_MODULES_PART: &str = "customXml/hmsVbaModules.xml";

/// VBA module classification matching MS-OVBA `PROJECT` stream & `MODULETYPE` metadata.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub enum VbaModuleKind {
    Standard,
    Class,
    Document,
    UserForm,
}

impl VbaModuleKind {
    pub fn as_str(self) -> &'static str {
        match self {
            VbaModuleKind::Standard => "Standard",
            VbaModuleKind::Class => "Class",
            VbaModuleKind::Document => "Document",
            VbaModuleKind::UserForm => "UserForm",
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        match s.trim().to_ascii_lowercase().as_str() {
            "standard" | "module" | "std" | "procedural" => Ok(VbaModuleKind::Standard),
            "class" | "cls" => Ok(VbaModuleKind::Class),
            "document" | "doc" | "sheet" | "workbook" => Ok(VbaModuleKind::Document),
            "userform" | "form" | "frm" => Ok(VbaModuleKind::UserForm),
            _ => Err(GridError::VbaError(format!(
                "unknown VBA module kind '{s}'"
            ))),
        }
    }
}

/// Kind of VBA procedure declared inside a module.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
pub enum VbaProcedureKind {
    Sub,
    Function,
    PropertyGet,
    PropertyLet,
    PropertySet,
}

impl VbaProcedureKind {
    pub fn as_str(self) -> &'static str {
        match self {
            VbaProcedureKind::Sub => "Sub",
            VbaProcedureKind::Function => "Function",
            VbaProcedureKind::PropertyGet => "Property Get",
            VbaProcedureKind::PropertyLet => "Property Let",
            VbaProcedureKind::PropertySet => "Property Set",
        }
    }
}

/// Extracted formal parameter metadata from a VBA `Sub` / `Function` signature.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct VbaParamInfo {
    pub name: String,
    pub by_val: bool,
    pub by_ref: bool,
    pub optional: bool,
    pub param_array: bool,
    pub type_name: Option<String>,
    pub default_value: Option<String>,
}

/// Extracted VBA procedure signature metadata.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct VbaProcedureSignature {
    pub name: String,
    pub kind: VbaProcedureKind,
    pub is_public: bool,
    pub params: Vec<VbaParamInfo>,
    pub return_type: Option<String>,
}

/// External library / project reference record from `VBA/dir`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct VbaReferenceInfo {
    pub name: String,
    pub libid: String,
}

fn default_true() -> bool {
    true
}

/// Supported MSForms UserForm widget kinds parsed from `.frm` / OVBA `\x03VBFrame`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
pub enum VbaUserFormControlKind {
    #[default]
    Label,
    TextBox,
    CommandButton,
    CheckBox,
    OptionButton,
    ListBox,
    ComboBox,
    Frame,
    MultiPage,
    TabStrip,
    ToggleButton,
    SpinButton,
    ScrollBar,
    Image,
    RefEdit,
}

impl VbaUserFormControlKind {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Label => "Label",
            Self::TextBox => "TextBox",
            Self::CommandButton => "CommandButton",
            Self::CheckBox => "CheckBox",
            Self::OptionButton => "OptionButton",
            Self::ListBox => "ListBox",
            Self::ComboBox => "ComboBox",
            Self::Frame => "Frame",
            Self::MultiPage => "MultiPage",
            Self::TabStrip => "TabStrip",
            Self::ToggleButton => "ToggleButton",
            Self::SpinButton => "SpinButton",
            Self::ScrollBar => "ScrollBar",
            Self::Image => "Image",
            Self::RefEdit => "RefEdit",
        }
    }

    pub fn as_prog_id(self) -> &'static str {
        match self {
            Self::Label => "Forms.Label.1",
            Self::TextBox => "Forms.TextBox.1",
            Self::CommandButton => "Forms.CommandButton.1",
            Self::CheckBox => "Forms.CheckBox.1",
            Self::OptionButton => "Forms.OptionButton.1",
            Self::ListBox => "Forms.ListBox.1",
            Self::ComboBox => "Forms.ComboBox.1",
            Self::Frame => "Forms.Frame.1",
            Self::MultiPage => "Forms.MultiPage.1",
            Self::TabStrip => "Forms.TabStrip.1",
            Self::ToggleButton => "Forms.ToggleButton.1",
            Self::SpinButton => "Forms.SpinButton.1",
            Self::ScrollBar => "Forms.ScrollBar.1",
            Self::Image => "Forms.Image.1",
            Self::RefEdit => "RefEdit.Ctrl",
        }
    }

    pub fn default_dimensions(self) -> (i32, i32) {
        match self {
            Self::CommandButton | Self::ToggleButton => (96, 28),
            Self::TextBox | Self::RefEdit => (150, 24),
            Self::ListBox => (150, 72),
            Self::Frame => (220, 120),
            Self::MultiPage | Self::TabStrip => (260, 150),
            Self::SpinButton => (28, 44),
            Self::ScrollBar => (140, 20),
            Self::Image => (120, 90),
            _ => (140, 22),
        }
    }

    pub fn parse_flexible(s: &str) -> Self {
        let norm = s.trim().to_ascii_lowercase().replace([' ', '_', '-'], "");
        if norm.contains("togglebutton") || norm == "toggle" {
            Self::ToggleButton
        } else if norm.contains("spinbutton") || norm == "spinner" {
            Self::SpinButton
        } else if norm.contains("optionbutton") || norm.contains("radiobutton") {
            Self::OptionButton
        } else if norm.contains("commandbutton") || norm == "button" || norm == "btn" {
            Self::CommandButton
        } else if norm.contains("textbox") || norm == "edit" {
            Self::TextBox
        } else if norm.contains("checkbox") {
            Self::CheckBox
        } else if norm.contains("listbox") {
            Self::ListBox
        } else if norm.contains("combobox") || norm.contains("dropdown") {
            Self::ComboBox
        } else if norm.contains("multipage") {
            Self::MultiPage
        } else if norm.contains("tabstrip") {
            Self::TabStrip
        } else if norm.contains("scrollbar") {
            Self::ScrollBar
        } else if norm.contains("refedit") {
            Self::RefEdit
        } else if norm.contains("frame") || norm.contains("groupbox") {
            Self::Frame
        } else if norm.contains("image") || norm == "picture" {
            Self::Image
        } else {
            Self::Label
        }
    }
}

/// Control descriptor inside a VBA `UserForm`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct VbaUserFormControlSpec {
    pub name: String,
    pub kind: VbaUserFormControlKind,
    #[serde(default)]
    pub caption: String,
    #[serde(default)]
    pub value: String,
    #[serde(default)]
    pub left: i32,
    #[serde(default)]
    pub top: i32,
    #[serde(default)]
    pub width: i32,
    #[serde(default)]
    pub height: i32,
    #[serde(default)]
    pub items: Vec<String>,
    #[serde(default)]
    pub parent: Option<String>,
    #[serde(default)]
    pub page_index: Option<i32>,
    #[serde(default)]
    pub min_val: Option<i32>,
    #[serde(default)]
    pub max_val: Option<i32>,
    #[serde(default)]
    pub small_change: Option<i32>,
    #[serde(default)]
    pub large_change: Option<i32>,
    #[serde(default)]
    pub picture_path: String,
    #[serde(default)]
    pub picture_data_b64: String,
    #[serde(default)]
    pub picture_size_mode: i32,
    #[serde(default = "default_true")]
    pub enabled: bool,
    #[serde(default = "default_true")]
    pub visible: bool,
}

impl Default for VbaUserFormControlSpec {
    fn default() -> Self {
        Self {
            name: String::new(),
            kind: VbaUserFormControlKind::Label,
            caption: String::new(),
            value: String::new(),
            left: 16,
            top: 16,
            width: 140,
            height: 24,
            items: Vec::new(),
            parent: None,
            page_index: None,
            min_val: None,
            max_val: None,
            small_change: None,
            large_change: None,
            picture_path: String::new(),
            picture_data_b64: String::new(),
            picture_size_mode: 0,
            enabled: true,
            visible: true,
        }
    }
}

/// Structured VBA `UserForm` designer layout extracted from `.frm`, `\x03VBFrame`, or API.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct VbaUserFormSpec {
    pub name: String,
    #[serde(default)]
    pub caption: String,
    #[serde(default)]
    pub width: i32,
    #[serde(default)]
    pub height: i32,
    #[serde(default)]
    pub controls: Vec<VbaUserFormControlSpec>,
}

fn extract_frm_prop_value(v_raw: &str) -> String {
    let trimmed = v_raw.trim_start();
    if let Some(rest) = trimmed.strip_prefix('"') {
        let mut out = String::new();
        let mut chars = rest.chars().peekable();
        while let Some(c) = chars.next() {
            if c == '"' {
                if chars.peek() == Some(&'"') {
                    out.push('"');
                    chars.next();
                } else {
                    break;
                }
            } else {
                out.push(c);
            }
        }
        return out;
    }
    trimmed
        .split('\'')
        .next()
        .unwrap_or(trimmed)
        .trim()
        .to_string()
}

fn parse_frm_num_prop(raw: &str, default: i32, form_twips: bool) -> i32 {
    let trim = raw.trim();
    let explicit_px = trim.ends_with("px");
    let cleaned = trim.trim_end_matches("px");
    if let Ok(n) = cleaned.parse::<f64>() {
        // Twips are 15 per pixel; use form_twips when header dims were in twips (> 900).
        if !explicit_px && (form_twips || n > 900.0) {
            (n / 15.0).round() as i32
        } else {
            n.round() as i32
        }
    } else {
        default
    }
}

fn parse_frm_bool_prop(raw: &str, default: bool) -> bool {
    let norm = raw.trim().to_ascii_lowercase();
    if matches!(norm.as_str(), "0" | "false" | "no") {
        false
    } else if matches!(norm.as_str(), "-1" | "1" | "true" | "yes") {
        true
    } else {
        default
    }
}

#[derive(Clone, Copy)]
enum FrmScope {
    Form,
    Control(usize),
    Page { parent_idx: usize, page_idx: i32 },
}

/// Separates optional `.frm` `VERSION 5.00 ... Begin ... End` designer header from UserForm code
/// and extracts a `VbaUserFormSpec` (supporting nested `Frame` and `MultiPage`/`Page` containers).
/// Returns `(userform_spec, remaining_vba_code)`.
pub fn split_userform_designer_and_code(
    form_name: &str,
    raw_text: &str,
) -> (Option<VbaUserFormSpec>, String) {
    let normalized = raw_text.replace("\r\n", "\n").replace('\r', "\n");
    let lines: Vec<&str> = normalized.lines().collect();
    let Some(begin_idx) = lines.iter().position(|l| {
        let t = l.trim_start();
        t.get(..5).is_some_and(|p| p.eq_ignore_ascii_case("Begin"))
            && t.as_bytes().get(5).is_some_and(u8::is_ascii_whitespace)
    }) else {
        return (None, raw_text.to_string());
    };
    let head_ok = lines[..begin_idx].iter().all(|l| {
        let t = l.trim();
        t.is_empty()
            || t.get(..7)
                .is_some_and(|p| p.eq_ignore_ascii_case("VERSION"))
            || t.get(..9)
                .is_some_and(|p| p.eq_ignore_ascii_case("Attribute"))
    });
    if !head_ok {
        return (None, raw_text.to_string());
    }

    let mut scope_stack: Vec<FrmScope> = Vec::new();
    let mut form_caption = form_name.to_string();
    let mut form_w = 340i32;
    let mut form_h = 220i32;
    let mut form_twips = false;
    let mut controls: Vec<VbaUserFormControlSpec> = Vec::new();
    let mut end_idx = lines.len();

    for (idx, line) in lines.iter().enumerate().skip(begin_idx) {
        let t = line.trim();
        let no_comment = t.split('\'').next().unwrap_or(t).trim();
        if t.get(..5).is_some_and(|p| p.eq_ignore_ascii_case("Begin"))
            && t.as_bytes().get(5).is_some_and(u8::is_ascii_whitespace)
        {
            let rest = t.get(5..).unwrap_or("").trim();
            let parts: Vec<&str> = rest.split_whitespace().collect();
            if scope_stack.is_empty() {
                scope_stack.push(FrmScope::Form);
            } else if parts.len() >= 2 {
                let type_tok = parts[0].to_ascii_lowercase();
                let cname = parts.last().copied().unwrap_or("Control").to_string();
                if (type_tok == "page" || type_tok.ends_with(".page"))
                    && matches!(
                        scope_stack.last(),
                        Some(FrmScope::Control(pidx)) if controls[*pidx].kind == VbaUserFormControlKind::MultiPage
                    )
                {
                    let Some(FrmScope::Control(pidx)) = scope_stack.last().copied() else {
                        unreachable!();
                    };
                    let page_idx = controls[pidx].items.len() as i32;
                    controls[pidx].items.push(cname);
                    scope_stack.push(FrmScope::Page {
                        parent_idx: pidx,
                        page_idx,
                    });
                } else {
                    let (parent_name, page_index, sibling_count) = match scope_stack.last() {
                        Some(FrmScope::Control(pidx)) => {
                            let pname = controls[*pidx].name.clone();
                            let cnt = controls
                                .iter()
                                .filter(|c| c.parent.as_deref() == Some(pname.as_str()))
                                .count();
                            (Some(pname), None, cnt)
                        }
                        Some(FrmScope::Page {
                            parent_idx,
                            page_idx,
                        }) => {
                            let pname = controls[*parent_idx].name.clone();
                            let cnt = controls
                                .iter()
                                .filter(|c| {
                                    c.parent.as_deref() == Some(pname.as_str())
                                        && c.page_index == Some(*page_idx)
                                })
                                .count();
                            (Some(pname), Some(*page_idx), cnt)
                        }
                        _ => (
                            None,
                            None,
                            controls.iter().filter(|c| c.parent.is_none()).count(),
                        ),
                    };

                    let kind = VbaUserFormControlKind::parse_flexible(parts[0]);
                    let (def_w, def_h) = kind.default_dimensions();
                    let top_base = if parent_name.is_some() { 22 } else { 16 };
                    let ctrl = VbaUserFormControlSpec {
                        name: cname.clone(),
                        kind,
                        caption: cname,
                        left: 16,
                        top: top_base + (sibling_count as i32) * 32,
                        width: def_w,
                        height: def_h,
                        parent: parent_name,
                        page_index,
                        ..Default::default()
                    };
                    let cidx = controls.len();
                    controls.push(ctrl);
                    scope_stack.push(FrmScope::Control(cidx));
                }
            }
            continue;
        }
        if no_comment.eq_ignore_ascii_case("End") {
            match scope_stack.pop() {
                Some(FrmScope::Form) | None => {
                    end_idx = idx + 1;
                    break;
                }
                Some(FrmScope::Control(_) | FrmScope::Page { .. }) => {}
            }
            continue;
        }
        if let Some((k, v_raw)) = t.split_once('=') {
            let key = k.trim().to_ascii_lowercase();
            let val_clean = extract_frm_prop_value(v_raw);
            match scope_stack.last() {
                Some(FrmScope::Control(cidx)) => {
                    let ctrl = &mut controls[*cidx];
                    match key.as_str() {
                        "caption" => ctrl.caption = val_clean,
                        "text" | "value" => ctrl.value = val_clean,
                        "left" => ctrl.left = parse_frm_num_prop(&val_clean, ctrl.left, form_twips),
                        "top" => ctrl.top = parse_frm_num_prop(&val_clean, ctrl.top, form_twips),
                        "width" => {
                            ctrl.width =
                                parse_frm_num_prop(&val_clean, ctrl.width, form_twips).max(16)
                        }
                        "height" => {
                            ctrl.height =
                                parse_frm_num_prop(&val_clean, ctrl.height, form_twips).max(14)
                        }
                        "min" => {
                            if let Ok(n) = val_clean.parse::<f64>() {
                                ctrl.min_val = Some(n.round() as i32);
                            }
                        }
                        "max" => {
                            if let Ok(n) = val_clean.parse::<f64>() {
                                ctrl.max_val = Some(n.round() as i32);
                            }
                        }
                        "smallchange" => {
                            if let Ok(n) = val_clean.parse::<f64>() {
                                ctrl.small_change = Some(n.round() as i32);
                            }
                        }
                        "largechange" => {
                            if let Ok(n) = val_clean.parse::<f64>() {
                                ctrl.large_change = Some(n.round() as i32);
                            }
                        }
                        "picture" | "picturepath" => ctrl.picture_path = val_clean,
                        "picturedatab64" => ctrl.picture_data_b64 = val_clean,
                        "picturesizemode" => {
                            if let Ok(n) = val_clean.parse::<i32>() {
                                ctrl.picture_size_mode = n;
                            }
                        }
                        "enabled" => ctrl.enabled = parse_frm_bool_prop(&val_clean, true),
                        "visible" => ctrl.visible = parse_frm_bool_prop(&val_clean, true),
                        "tabs" | "pages" | "items" => {
                            let list: Vec<String> = val_clean
                                .split([';', '|'])
                                .map(|s| s.trim().to_string())
                                .filter(|s| !s.is_empty())
                                .collect();
                            if !list.is_empty() {
                                ctrl.items = list;
                            }
                        }
                        _ => {}
                    }
                }
                Some(FrmScope::Page {
                    parent_idx,
                    page_idx,
                }) => {
                    if key == "caption" {
                        if let Some(slot) = controls[*parent_idx].items.get_mut(*page_idx as usize)
                        {
                            *slot = val_clean;
                        }
                    }
                }
                Some(FrmScope::Form) => match key.as_str() {
                    "caption" => form_caption = val_clean,
                    "clientwidth" | "width" => {
                        if !val_clean.trim().ends_with("px")
                            && val_clean.trim().parse::<f64>().is_ok_and(|n| n > 900.0)
                        {
                            form_twips = true;
                        }
                        form_w = parse_frm_num_prop(&val_clean, form_w, form_twips).max(180);
                    }
                    "clientheight" | "height" => {
                        if !val_clean.trim().ends_with("px")
                            && val_clean.trim().parse::<f64>().is_ok_and(|n| n > 900.0)
                        {
                            form_twips = true;
                        }
                        form_h = parse_frm_num_prop(&val_clean, form_h, form_twips).max(120);
                    }
                    _ => {}
                },
                None => {}
            }
        }
    }

    let remaining = lines[end_idx..].join("\n");
    (
        Some(VbaUserFormSpec {
            name: form_name.to_string(),
            caption: form_caption,
            width: form_w,
            height: form_h,
            controls,
        }),
        remaining,
    )
}

fn sanitize_frm_str(s: &str) -> String {
    s.replace(['\r', '\n'], " ").replace('"', "'")
}

fn frm_type_name(kind: VbaUserFormControlKind) -> &'static str {
    match kind {
        VbaUserFormControlKind::Label => "MSForms.Label",
        VbaUserFormControlKind::TextBox => "MSForms.TextBox",
        VbaUserFormControlKind::CommandButton => "MSForms.CommandButton",
        VbaUserFormControlKind::CheckBox => "MSForms.CheckBox",
        VbaUserFormControlKind::OptionButton => "MSForms.OptionButton",
        VbaUserFormControlKind::ListBox => "MSForms.ListBox",
        VbaUserFormControlKind::ComboBox => "MSForms.ComboBox",
        VbaUserFormControlKind::Frame => "MSForms.Frame",
        VbaUserFormControlKind::MultiPage => "MSForms.MultiPage",
        VbaUserFormControlKind::TabStrip => "MSForms.TabStrip",
        VbaUserFormControlKind::ToggleButton => "MSForms.ToggleButton",
        VbaUserFormControlKind::SpinButton => "MSForms.SpinButton",
        VbaUserFormControlKind::ScrollBar => "MSForms.ScrollBar",
        VbaUserFormControlKind::Image => "MSForms.Image",
        VbaUserFormControlKind::RefEdit => "RefEdit.Ctrl",
    }
}

fn write_frm_control_block(
    out: &mut String,
    depth: usize,
    ctrl: &VbaUserFormControlSpec,
    all_controls: &[VbaUserFormControlSpec],
) {
    use std::fmt::Write as _;
    let pad = "   ".repeat(depth);
    let ip = "   ".repeat(depth + 1);
    let _ = writeln!(out, "{pad}Begin {} {}", frm_type_name(ctrl.kind), ctrl.name);
    if !ctrl.caption.is_empty()
        || matches!(
            ctrl.kind,
            VbaUserFormControlKind::Label
                | VbaUserFormControlKind::CommandButton
                | VbaUserFormControlKind::CheckBox
                | VbaUserFormControlKind::OptionButton
                | VbaUserFormControlKind::ToggleButton
                | VbaUserFormControlKind::Frame
        )
    {
        let _ = writeln!(
            out,
            "{ip}Caption         =   \"{}\"",
            sanitize_frm_str(&ctrl.caption)
        );
    }
    if !ctrl.value.is_empty() {
        let _ = writeln!(
            out,
            "{ip}Value           =   \"{}\"",
            sanitize_frm_str(&ctrl.value)
        );
    }
    let _ = writeln!(
        out,
        "{ip}Left            =   {}",
        ctrl.left.saturating_mul(15)
    );
    let _ = writeln!(
        out,
        "{ip}Top             =   {}",
        ctrl.top.saturating_mul(15)
    );
    let _ = writeln!(
        out,
        "{ip}Width           =   {}",
        ctrl.width.max(16).saturating_mul(15)
    );
    let _ = writeln!(
        out,
        "{ip}Height          =   {}",
        ctrl.height.max(14).saturating_mul(15)
    );
    if let Some(mn) = ctrl.min_val {
        let _ = writeln!(out, "{ip}Min             =   {mn}");
    }
    if let Some(mx) = ctrl.max_val {
        let _ = writeln!(out, "{ip}Max             =   {mx}");
    }
    if let Some(sc) = ctrl.small_change {
        let _ = writeln!(out, "{ip}SmallChange     =   {sc}");
    }
    if let Some(lc) = ctrl.large_change {
        let _ = writeln!(out, "{ip}LargeChange     =   {lc}");
    }
    if !ctrl.enabled {
        let _ = writeln!(out, "{ip}Enabled         =   0");
    }
    if !ctrl.visible {
        let _ = writeln!(out, "{ip}Visible         =   0");
    }
    if !ctrl.picture_path.is_empty() {
        let _ = writeln!(
            out,
            "{ip}Picture         =   \"{}\"",
            sanitize_frm_str(&ctrl.picture_path)
        );
    }
    if !ctrl.picture_data_b64.is_empty() {
        let _ = writeln!(
            out,
            "{ip}PictureDataB64  =   \"{}\"",
            sanitize_frm_str(&ctrl.picture_data_b64)
        );
    }
    if ctrl.picture_size_mode != 0 {
        let _ = writeln!(out, "{ip}PictureSizeMode =   {}", ctrl.picture_size_mode);
    }
    if ctrl.kind == VbaUserFormControlKind::MultiPage {
        let max_child_page = all_controls
            .iter()
            .filter(|c| {
                c.parent
                    .as_deref()
                    .is_some_and(|p| p.eq_ignore_ascii_case(&ctrl.name))
            })
            .filter_map(|c| c.page_index)
            .max()
            .unwrap_or(0);
        let page_cnt = ctrl.items.len().max((max_child_page + 1).max(1) as usize);
        let ppad = "   ".repeat(depth + 1);
        let pip = "   ".repeat(depth + 2);
        for p_idx in 0..page_cnt {
            let p_label = ctrl
                .items
                .get(p_idx)
                .cloned()
                .unwrap_or_else(|| format!("Page{}", p_idx + 1));
            let _ = writeln!(out, "{ppad}Begin MSForms.Page Page{}", p_idx + 1);
            let _ = writeln!(
                out,
                "{pip}Caption         =   \"{}\"",
                sanitize_frm_str(&p_label)
            );
            for child in all_controls.iter().filter(|c| {
                c.parent
                    .as_deref()
                    .is_some_and(|p| p.eq_ignore_ascii_case(&ctrl.name))
                    && c.page_index.unwrap_or(0) as usize == p_idx
            }) {
                write_frm_control_block(out, depth + 2, child, all_controls);
            }
            let _ = writeln!(out, "{ppad}End");
        }
    } else {
        if !ctrl.items.is_empty() {
            let joined = ctrl
                .items
                .iter()
                .map(|it| sanitize_frm_str(it).replace(';', ","))
                .collect::<Vec<_>>()
                .join(";");
            let _ = writeln!(out, "{ip}Items           =   \"{joined}\"");
        }
        if ctrl.kind == VbaUserFormControlKind::Frame {
            for child in all_controls.iter().filter(|c| {
                c.parent
                    .as_deref()
                    .is_some_and(|p| p.eq_ignore_ascii_case(&ctrl.name))
            }) {
                write_frm_control_block(out, depth + 1, child, all_controls);
            }
        }
    }
    let _ = writeln!(out, "{pad}End");
}

/// Serialize a structured [`VbaUserFormSpec`] and clean VBA code body into an Excel `.frm` module source.
pub fn format_vba_userform_frm(spec: &VbaUserFormSpec, code_body: &str) -> String {
    use std::fmt::Write as _;
    let form_name = if spec.name.trim().is_empty() {
        "UserForm1"
    } else {
        spec.name.trim()
    };
    let mut out = String::new();
    let _ = writeln!(out, "VERSION 5.00");
    let _ = writeln!(
        out,
        "Begin {{C62A69F0-16DC-11CE-9E98-00AA00574A4F}} {form_name}"
    );
    let _ = writeln!(
        out,
        "   Caption         =   \"{}\"",
        sanitize_frm_str(&spec.caption)
    );
    let _ = writeln!(
        out,
        "   ClientHeight    =   {}",
        spec.height.max(120).saturating_mul(15)
    );
    let _ = writeln!(
        out,
        "   ClientWidth     =   {}",
        spec.width.max(180).saturating_mul(15)
    );
    for ctrl in &spec.controls {
        let has_valid_parent = ctrl.parent.as_deref().is_some_and(|p| {
            spec.controls.iter().any(|cand| {
                cand.name.eq_ignore_ascii_case(p)
                    && matches!(
                        cand.kind,
                        VbaUserFormControlKind::Frame | VbaUserFormControlKind::MultiPage
                    )
            })
        });
        if !has_valid_parent {
            write_frm_control_block(&mut out, 1, ctrl, &spec.controls);
        }
    }
    let _ = writeln!(out, "End");
    let code_trim = code_body.trim_start_matches(['\r', '\n']);
    if !code_trim.is_empty() {
        out.push_str(&code_trim.replace("\r\n", "\n"));
        if !out.ends_with('\n') {
            out.push('\n');
        }
    }
    out
}

/// Parsed VBA module metadata and clean source code.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct VbaModuleInfo {
    pub name: String,
    pub stream_name: String,
    pub kind: VbaModuleKind,
    pub text_offset: u32,
    pub source: String,
    pub raw_source: String,
    pub attributes: Vec<(String, String)>,
    pub procedures: Vec<VbaProcedureSignature>,
    #[serde(default)]
    pub userform_spec: Option<VbaUserFormSpec>,
    #[serde(default)]
    pub user_edited: bool,
}

/// Decoded VBA project container extracted from `xl/vbaProject.bin` or managed programmatically.
#[derive(Debug, Clone, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct VbaProjectInfo {
    pub project_name: String,
    pub sys_kind: u32,
    pub lcid: u32,
    pub codepage: u16,
    pub doc_string: String,
    pub references: Vec<VbaReferenceInfo>,
    pub modules: Vec<VbaModuleInfo>,
    #[serde(default)]
    pub removed_modules: Vec<String>,
    pub parse_error: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
struct CustomVbaOverlay {
    #[serde(default)]
    modules: Vec<VbaModuleInfo>,
    #[serde(default)]
    removed_modules: Vec<String>,
}

impl VbaProjectInfo {
    pub fn with_parse_error(err: String) -> Self {
        Self {
            project_name: String::new(),
            sys_kind: 0,
            lcid: 0,
            codepage: 1252,
            doc_string: String::new(),
            references: Vec::new(),
            modules: Vec::new(),
            removed_modules: Vec::new(),
            parse_error: Some(err),
        }
    }

    pub fn has_custom_overlay(&self) -> bool {
        !self.removed_modules.is_empty() || self.modules.iter().any(|m| m.user_edited)
    }

    pub fn to_custom_modules_xml_bytes(&self) -> Result<Vec<u8>, GridError> {
        use quick_xml::events::{BytesDecl, BytesText, Event};
        use quick_xml::Writer;
        let payload = CustomVbaOverlay {
            modules: self
                .modules
                .iter()
                .filter(|m| m.user_edited)
                .cloned()
                .collect(),
            removed_modules: self.removed_modules.clone(),
        };
        let json = serde_json::to_string(&payload)
            .map_err(|e| GridError::VbaError(format!("serialize VBA modules failed: {e}")))?;
        let mut buf = Vec::new();
        let mut w = Writer::new(&mut buf);
        w.write_event(Event::Decl(BytesDecl::new(
            "1.0",
            Some("UTF-8"),
            Some("yes"),
        )))
        .map_err(|e| GridError::Ooxml(e.to_string()))?;
        w.create_element("HmsVbaModules")
            .with_attribute(("version", "1"))
            .write_inner_content(|w| {
                w.create_element("Payload")
                    .write_text_content(BytesText::new(&json))?;
                Ok(())
            })
            .map_err(|e| GridError::Ooxml(e.to_string()))?;
        Ok(buf)
    }

    pub fn merge_custom_modules_xml_bytes(
        proj_opt: &mut Option<Self>,
        bytes: &[u8],
    ) -> Result<(), GridError> {
        use quick_xml::events::Event;
        use quick_xml::Reader;
        let mut reader = Reader::from_reader(bytes);
        reader.config_mut().trim_text(false);
        let mut buf = Vec::new();
        let mut in_payload = false;
        let mut json_buf = String::new();
        loop {
            buf.clear();
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(e)) if e.name().local_name().as_ref() == "Payload" => {
                    in_payload = true;
                }
                Ok(Event::End(e)) if e.name().local_name().as_ref() == "Payload" => {
                    in_payload = false;
                }
                Ok(ev @ (Event::Text(_) | Event::CData(_) | Event::GeneralRef(_)))
                    if in_payload =>
                {
                    crate::ooxml::push_xml_text_or_ref(&mut json_buf, &ev)?;
                }
                Ok(Event::Eof) => break,
                Ok(_) => {}
                Err(e) => {
                    return Err(GridError::Ooxml(format!(
                        "malformed customXml/hmsVbaModules.xml: {e}"
                    )));
                }
            }
        }
        if json_buf.trim().is_empty() {
            return Err(GridError::Ooxml(
                "missing <Payload> in customXml/hmsVbaModules.xml".into(),
            ));
        }
        let overlay: CustomVbaOverlay = serde_json::from_str(&json_buf).map_err(|e| {
            GridError::Ooxml(format!("invalid JSON in customXml/hmsVbaModules.xml: {e}"))
        })?;
        let proj = proj_opt.get_or_insert_with(|| Self {
            project_name: "VBAProject".to_string(),
            sys_kind: 3,
            lcid: 0x0409,
            codepage: 1252,
            doc_string: String::new(),
            references: Vec::new(),
            modules: Vec::new(),
            removed_modules: Vec::new(),
            parse_error: None,
        });
        for rem in overlay.removed_modules {
            proj.modules.retain(|m| !m.name.eq_ignore_ascii_case(&rem));
            if !proj
                .removed_modules
                .iter()
                .any(|x| x.eq_ignore_ascii_case(&rem))
            {
                proj.removed_modules.push(rem);
            }
        }
        for mut m in overlay.modules {
            m.user_edited = true;
            if let Some(slot) = proj
                .modules
                .iter_mut()
                .find(|x| x.name.eq_ignore_ascii_case(&m.name))
            {
                *slot = m;
            } else {
                proj.modules.push(m);
            }
        }
        Ok(())
    }

    pub fn find_module(&self, name: &str) -> Option<&VbaModuleInfo> {
        self.modules
            .iter()
            .find(|m| m.name.eq_ignore_ascii_case(name))
    }

    pub fn has_callable_function(&self, func_name: &str) -> bool {
        self.modules.iter().any(|m| {
            m.kind == VbaModuleKind::Standard
                && m.procedures.iter().any(|p| {
                    p.kind == VbaProcedureKind::Function && p.name.eq_ignore_ascii_case(func_name)
                })
        })
    }
}
