//! Pure-Rust Phase 5 VBA UserForm specification and lightweight `.frm` `Begin ... End` parser.

use std::borrow::Cow;

use serde::{Deserialize, Serialize};

/// Supported VBA UserForm control kinds for UI preview/rendering.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum UserFormControlKind {
    Label,
    TextBox,
    CommandButton,
    CheckBox,
    ComboBox,
    ListBox,
    Frame,
}

/// A single control inside a [`UserFormSpec`].
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
pub struct UserFormControl {
    pub kind: UserFormControlKind,
    pub name: String,
    pub caption: String,
    pub text: String,
    pub checked: bool,
    pub left: f32,
    pub top: f32,
    pub width: f32,
    pub height: f32,
}

impl UserFormControl {
    fn new(kind: UserFormControlKind, name: String) -> Self {
        let default_caption = match kind {
            UserFormControlKind::Label
            | UserFormControlKind::CommandButton
            | UserFormControlKind::CheckBox
            | UserFormControlKind::Frame => name.clone(),
            UserFormControlKind::TextBox | UserFormControlKind::ComboBox | UserFormControlKind::ListBox => String::new(),
        };
        Self { kind, name, caption: default_caption, text: String::new(), checked: false, left: 0.0, top: 0.0, width: 120.0, height: 24.0 }
    }
}

/// Parsed specification for a VBA UserForm (`.frm` designer block and/or form attributes).
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
pub struct UserFormSpec {
    pub name: String,
    pub caption: String,
    pub width: f32,
    pub height: f32,
    pub controls: Vec<UserFormControl>,
}

enum BlockFrame {
    Form,
    Control(usize),
    Ignored,
}

/// Parses a VBA `.frm` designer `Begin ... End` definition (and `Attribute` captions/names)
/// into a [`UserFormSpec`]. Returns `None` for ordinary code modules without a form definition.
pub fn parse_userform_spec(source: &str) -> Option<UserFormSpec> {
    let mut spec = UserFormSpec { name: String::new(), caption: String::new(), width: 360.0, height: 240.0, controls: Vec::new() };
    let mut stack: Vec<BlockFrame> = Vec::new();
    let mut found_form = false;

    for raw_line in source.lines() {
        let line = raw_line.trim();
        if line.is_empty() || line.starts_with('\'') {
            continue;
        }
        if let Some((type_token, name)) = parse_begin_header(line) {
            handle_begin(&type_token, &name, &mut stack, &mut spec, &mut found_form);
            continue;
        }
        if line.eq_ignore_ascii_case("end") && !stack.is_empty() {
            let _ = stack.pop();
            continue;
        }
        if !stack.is_empty() {
            if let Some((key, val)) = split_prop_assignment(line) {
                apply_block_property(&stack, &mut spec, key, val);
            }
            continue;
        }
        apply_attribute_line(line, &mut spec, &mut found_form);
    }

    if !found_form {
        return None;
    }
    if spec.name.is_empty() {
        spec.name = "UserForm1".to_string();
    }
    if spec.caption.is_empty() {
        spec.caption = spec.name.clone();
    }
    Some(spec)
}

/// Strips leading `.frm` `VERSION` and balanced `Begin ... End` designer blocks before VBA lexing,
/// preserving line numbers by replacing stripped lines with empty lines.
pub fn strip_userform_header(source: &str) -> Cow<'_, str> {
    let first_non_empty = source.lines().map(str::trim).find(|l| !l.is_empty());
    let Some(first) = first_non_empty else {
        return Cow::Borrowed(source);
    };
    if !starts_with_word_ci(first, "version") && !starts_with_word_ci(first, "begin") {
        return Cow::Borrowed(source);
    }

    let mut out = String::with_capacity(source.len());
    let mut depth = 0usize;
    let mut in_header = true;
    for raw_line in source.split_inclusive('\n') {
        let line_no_nl = raw_line.trim_end_matches(['\r', '\n']);
        let trimmed = line_no_nl.trim();
        let newline = &raw_line[line_no_nl.len()..];
        if in_header {
            if depth > 0 {
                if parse_begin_header(trimmed).is_some() {
                    depth += 1;
                } else if trimmed.eq_ignore_ascii_case("end") {
                    depth -= 1;
                    if depth == 0 {
                        in_header = false;
                    }
                }
                out.push_str(newline);
                continue;
            }
            if trimmed.is_empty() || starts_with_word_ci(trimmed, "version") {
                out.push_str(newline);
                continue;
            }
            if parse_begin_header(trimmed).is_some() {
                depth = 1;
                out.push_str(newline);
                continue;
            }
            in_header = false;
        }
        out.push_str(raw_line);
    }
    Cow::Owned(out)
}

fn starts_with_word_ci(line: &str, word: &str) -> bool {
    if line.len() < word.len() {
        return false;
    }
    let Some((prefix, rest)) = line.split_at_checked(word.len()) else {
        return false;
    };
    prefix.eq_ignore_ascii_case(word) && (rest.is_empty() || rest.starts_with(char::is_whitespace))
}

fn parse_begin_header(line: &str) -> Option<(String, String)> {
    if !starts_with_word_ci(line, "begin") {
        return None;
    }
    let rest = line[5..].trim();
    let mut parts = rest.split_whitespace();
    let type_token = parts.next()?;
    let name = parts.next().unwrap_or("");
    Some((type_token.to_string(), name.to_string()))
}

fn handle_begin(type_token: &str, name: &str, stack: &mut Vec<BlockFrame>, spec: &mut UserFormSpec, found_form: &mut bool) {
    if stack.is_empty() {
        if is_form_type(type_token) {
            *found_form = true;
            if !name.is_empty() {
                spec.name = name.to_string();
            }
            stack.push(BlockFrame::Form);
        } else if let Some(kind) = parse_control_kind(type_token) {
            *found_form = true;
            let idx = spec.controls.len();
            spec.controls.push(UserFormControl::new(kind, name.to_string()));
            stack.push(BlockFrame::Control(idx));
        } else {
            stack.push(BlockFrame::Ignored);
        }
        return;
    }
    if let Some(kind) = parse_control_kind(type_token) {
        let idx = spec.controls.len();
        spec.controls.push(UserFormControl::new(kind, name.to_string()));
        stack.push(BlockFrame::Control(idx));
    } else {
        stack.push(BlockFrame::Ignored);
    }
}

fn is_form_type(type_token: &str) -> bool {
    if type_token.starts_with('{') && type_token.ends_with('}') {
        return true;
    }
    let short = type_token.rsplit('.').next().unwrap_or(type_token);
    short.eq_ignore_ascii_case("userform") || short.eq_ignore_ascii_case("form")
}

fn parse_control_kind(type_token: &str) -> Option<UserFormControlKind> {
    let short = type_token.rsplit('.').next().unwrap_or(type_token);
    match short.to_ascii_lowercase().as_str() {
        "label" => Some(UserFormControlKind::Label),
        "textbox" => Some(UserFormControlKind::TextBox),
        "commandbutton" => Some(UserFormControlKind::CommandButton),
        "checkbox" => Some(UserFormControlKind::CheckBox),
        "combobox" => Some(UserFormControlKind::ComboBox),
        "listbox" => Some(UserFormControlKind::ListBox),
        "frame" => Some(UserFormControlKind::Frame),
        _ => None,
    }
}

fn split_prop_assignment(line: &str) -> Option<(&str, &str)> {
    let (k, v) = line.split_once('=')?;
    Some((k.trim(), v.trim()))
}

fn apply_block_property(stack: &[BlockFrame], spec: &mut UserFormSpec, key: &str, val: &str) {
    let Some(top) = stack.last() else {
        return;
    };
    match *top {
        BlockFrame::Form => match key.to_ascii_lowercase().as_str() {
            "caption" => spec.caption = parse_frm_string(val),
            "clientwidth" | "width" => {
                if let Some(n) = parse_frm_f32(val) {
                    spec.width = n;
                }
            }
            "clientheight" | "height" => {
                if let Some(n) = parse_frm_f32(val) {
                    spec.height = n;
                }
            }
            _ => {}
        },
        BlockFrame::Control(idx) => {
            if let Some(ctrl) = spec.controls.get_mut(idx) {
                apply_control_property(ctrl, key, val);
            }
        }
        BlockFrame::Ignored => {}
    }
}

fn apply_control_property(ctrl: &mut UserFormControl, key: &str, val: &str) {
    match key.to_ascii_lowercase().as_str() {
        "caption" => ctrl.caption = parse_frm_string(val),
        "text" => ctrl.text = parse_frm_string(val),
        "value" => match ctrl.kind {
            UserFormControlKind::CheckBox => ctrl.checked = parse_frm_bool(val),
            UserFormControlKind::TextBox | UserFormControlKind::ComboBox | UserFormControlKind::ListBox => {
                ctrl.text = parse_frm_string(val);
            }
            UserFormControlKind::Label | UserFormControlKind::CommandButton | UserFormControlKind::Frame => {}
        },
        "left" => {
            if let Some(n) = parse_frm_f32(val) {
                ctrl.left = n;
            }
        }
        "top" => {
            if let Some(n) = parse_frm_f32(val) {
                ctrl.top = n;
            }
        }
        "width" => {
            if let Some(n) = parse_frm_f32(val) {
                ctrl.width = n;
            }
        }
        "height" => {
            if let Some(n) = parse_frm_f32(val) {
                ctrl.height = n;
            }
        }
        _ => {}
    }
}

fn apply_attribute_line(line: &str, spec: &mut UserFormSpec, found_form: &mut bool) {
    if !starts_with_word_ci(line, "attribute") {
        return;
    }
    let rest = line[9..].trim();
    let Some((key, val)) = split_prop_assignment(rest) else {
        return;
    };
    match key.to_ascii_lowercase().as_str() {
        "vb_name" => {
            let parsed = parse_frm_string(val);
            if !parsed.is_empty() && spec.name.is_empty() {
                spec.name = parsed;
            }
        }
        "vb_caption" | "caption" => {
            *found_form = true;
            spec.caption = parse_frm_string(val);
        }
        "vb_base" => {
            let parsed = parse_frm_string(val);
            if is_userform_vb_base(&parsed) {
                *found_form = true;
            }
        }
        _ => {}
    }
}

fn is_userform_vb_base(parsed: &str) -> bool {
    let upper = parsed.to_ascii_uppercase();
    // Never classify Excel Workbook (`00020819`) or Worksheet (`00020820`) document modules as forms.
    if upper.contains("00020819") || upper.contains("00020820") {
        return false;
    }
    // MSForms.UserForm CLSID.
    if upper.contains("C62A69F0-16DC-11CE-9E98-00AA00574A4F") {
        return true;
    }
    // Dual-GUID UserForm base format: `0{...}{...}` with at least two non-empty `{...}` segments.
    count_guid_segments(&upper) >= 2
}

fn count_guid_segments(s: &str) -> usize {
    let mut count = 0usize;
    let mut rest = s;
    while let Some(open) = rest.find('{') {
        let after_open = &rest[open + 1..];
        let Some(close) = after_open.find('}') else {
            break;
        };
        if close > 0 {
            count += 1;
        }
        rest = &after_open[close + 1..];
    }
    count
}

fn strip_inline_comment(val: &str) -> &str {
    let mut in_quotes = false;
    let bytes = val.as_bytes();
    let mut i = 0usize;
    while i < bytes.len() {
        match bytes[i] {
            b'"' => in_quotes = !in_quotes,
            b'\'' if !in_quotes => return val[..i].trim(),
            _ => {}
        }
        i += 1;
    }
    val.trim()
}

fn parse_frm_string(val: &str) -> String {
    let clean = strip_inline_comment(val);
    if clean.starts_with('"') && clean.ends_with('"') && clean.len() >= 2 {
        clean[1..clean.len() - 1].replace("\"\"", "\"")
    } else {
        clean.to_string()
    }
}

fn parse_frm_f32(val: &str) -> Option<f32> {
    let clean = strip_inline_comment(val);
    clean.parse::<f32>().ok().filter(|v| v.is_finite())
}

fn parse_frm_bool(val: &str) -> bool {
    let clean = strip_inline_comment(val);
    if clean.eq_ignore_ascii_case("true") {
        return true;
    }
    if clean.eq_ignore_ascii_case("false") {
        return false;
    }
    clean.parse::<i64>().is_ok_and(|n| n != 0)
}

#[cfg(test)]
mod tests {
    use super::{UserFormControlKind, parse_userform_spec, strip_userform_header};

    #[test]
    fn parses_standard_frm_controls_and_captions() -> Result<(), Box<dyn std::error::Error>> {
        let frm = r#"VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} OrderForm
   Caption         =   "Order ""Entry"""
   ClientHeight    =   300
   ClientWidth     =   420
   Begin MSForms.Label lblCustomer
      Caption = "Customer:"
      Left = 10
      Top = 12
      Width = 80
      Height = 20
   End
   Begin MSForms.TextBox txtCustomer
      Text = "Acme"
      Left = 100
      Top = 10
      Width = 180
      Height = 24
   End
   Begin MSForms.CheckBox chkRush
      Caption = "Rush"
      Value = -1  'True
      Left = 10
      Top = 44
   End
   Begin MSForms.CommandButton btnSubmit
      Caption = "Submit"
      Left = 100
      Top = 80
   End
End
Attribute VB_Name = "OrderForm"
Private Sub btnSubmit_Click()
    Range("A1").Value = "Submitted"
End Sub
"#;
        let spec = parse_userform_spec(frm).ok_or("expected UserFormSpec")?;
        assert_eq!(spec.name, "OrderForm");
        assert_eq!(spec.caption, "Order \"Entry\"");
        assert_eq!(spec.width, 420.0);
        assert_eq!(spec.height, 300.0);
        assert_eq!(spec.controls.len(), 4);
        assert_eq!(spec.controls[0].kind, UserFormControlKind::Label);
        assert_eq!(spec.controls[0].caption, "Customer:");
        assert_eq!(spec.controls[1].kind, UserFormControlKind::TextBox);
        assert_eq!(spec.controls[1].text, "Acme");
        assert_eq!(spec.controls[2].kind, UserFormControlKind::CheckBox);
        assert!(spec.controls[2].checked);
        assert_eq!(spec.controls[3].kind, UserFormControlKind::CommandButton);
        assert_eq!(spec.controls[3].name, "btnSubmit");

        let stripped = strip_userform_header(frm);
        assert!(!stripped.contains("Begin {"));
        assert!(stripped.contains("Private Sub btnSubmit_Click()"));
        Ok(())
    }

    #[test]
    fn returns_none_for_standard_vba_modules() {
        let code = "Attribute VB_Name = \"Module1\"\nSub Hello()\nEnd Sub\n";
        assert!(parse_userform_spec(code).is_none());
    }

    #[test]
    fn parses_nested_frames_attribute_caption_and_compiles_click_handler() -> Result<(), Box<dyn std::error::Error>> {
        let attr_only = "Attribute VB_Name = \"Dlg\"\nAttribute VB_Caption = \"Quick Dialog\"\n";
        let attr_spec = parse_userform_spec(attr_only).ok_or("expected spec from VB_Caption")?;
        assert_eq!(attr_spec.name, "Dlg");
        assert_eq!(attr_spec.caption, "Quick Dialog");

        let frm = r#"VERSION 5.00
Begin UserForm CalcForm
    Caption = "Calculator"
    Begin MSForms.Frame Frame1
        Begin Label lblHint
            Caption = "Ready"
        End
    End
    Begin CommandButton btnRun
        Caption = "Run"
    End
End
Public Function btnRun_Click() As Long
    btnRun_Click = 77
End Function
"#;
        let spec = parse_userform_spec(frm).ok_or("expected UserFormSpec")?;
        assert_eq!(spec.controls.len(), 3);
        assert_eq!(spec.controls[0].kind, UserFormControlKind::Frame);
        assert_eq!(spec.controls[0].name, "Frame1");
        assert_eq!(spec.controls[1].kind, UserFormControlKind::Label);
        assert_eq!(spec.controls[1].name, "lblHint");
        assert_eq!(spec.controls[2].kind, UserFormControlKind::CommandButton);
        assert_eq!(spec.controls[2].name, "btnRun");
        assert_eq!(crate::vm::run_source_function(frm, "btnRun_Click", &[])?, crate::variant::Variant::Int(77));
        Ok(())
    }

    #[test]
    fn vb_base_rejects_workbook_and_worksheet_modules_and_accepts_forms() -> Result<(), Box<dyn std::error::Error>> {
        let this_workbook = "Attribute VB_Name = \"ThisWorkbook\"\nAttribute VB_Base = \"0{00020819-0000-0000-C000-000000000046}\"\n";
        assert!(parse_userform_spec(this_workbook).is_none());

        let sheet1 = "Attribute VB_Name = \"Sheet1\"\nAttribute VB_Base = \"0{00020820-0000-0000-C000-000000000046}\"\n";
        assert!(parse_userform_spec(sheet1).is_none());

        let dual_guid_form = "Attribute VB_Name = \"FrmDual\"\nAttribute VB_Base = \"0{21983F5E-1111-2222-3333-444455556666}{9412764F-AAAA-BBBB-CCCC-DDDDEEEEFFFF}\"\n";
        let dual_spec = parse_userform_spec(dual_guid_form).ok_or("expected form for dual GUID VB_Base")?;
        assert_eq!(dual_spec.name, "FrmDual");

        let msforms_clsid = "Attribute VB_Name = \"FrmClsid\"\nAttribute VB_Base = \"0{C62A69F0-16DC-11CE-9E98-00AA00574A4F}\"\n";
        let clsid_spec = parse_userform_spec(msforms_clsid).ok_or("expected form for MSForms.UserForm CLSID")?;
        assert_eq!(clsid_spec.name, "FrmClsid");

        Ok(())
    }

    #[test]
    fn parses_combobox_listbox_and_frame_controls() -> Result<(), Box<dyn std::error::Error>> {
        let frm = r#"VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} PickerForm
   Caption = "Picker"
   Begin MSForms.Frame fraOptions
      Caption = "Options"
   End
   Begin MSForms.ComboBox cboRegion
      Text = "North"
   End
   Begin MSForms.ListBox lstItems
      Value = "Alpha"
   End
End
"#;
        let spec = parse_userform_spec(frm).ok_or("expected UserFormSpec")?;
        assert_eq!(spec.controls.len(), 3);
        assert_eq!(spec.controls[0].kind, UserFormControlKind::Frame);
        assert_eq!(spec.controls[0].caption, "Options");
        assert_eq!(spec.controls[1].kind, UserFormControlKind::ComboBox);
        assert_eq!(spec.controls[1].text, "North");
        assert_eq!(spec.controls[2].kind, UserFormControlKind::ListBox);
        assert_eq!(spec.controls[2].text, "Alpha");
        Ok(())
    }
}
