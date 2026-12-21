//! Interactive preview of VBA UserForm modules (`Begin ... End` control blocks).
//!
//! Uses `gridcraft_engine::vba::parse_userform_spec` to parse `.frm` control definitions and
//! renders `Label`, `TextBox`, `CheckBox`, `ComboBox`, `ListBox`, `Frame`, and `CommandButton`
//! controls in an egui preview card. Clicking a `CommandButton` dispatches `<ButtonName>_Click`
//! through `vba.run`.

use std::collections::HashMap;

use egui::{Stroke, StrokeKind, Ui, vec2};
pub use gridcraft_engine::vba::{UserFormControl, UserFormControlKind, UserFormSpec, parse_userform_spec};

use crate::theme::{self, Tokens};

/// Interactive control values held while previewing a UserForm in the VBA editor.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct FormPreviewValues {
    pub texts: HashMap<String, String>,
    pub checks: HashMap<String, bool>,
}

/// Parses a VBA UserForm source into a [`UserFormSpec`], applying `module_name` if the form
/// header omits a name.
pub fn parse_form_preview(module_name: &str, source: &str) -> Option<UserFormSpec> {
    let mut spec = parse_userform_spec(source)?;
    if spec.name == "UserForm1" && !module_name.is_empty() {
        let had_default_caption = spec.caption == spec.name;
        spec.name = module_name.to_string();
        if had_default_caption {
            spec.caption = spec.name.clone();
        }
    }
    Some(spec)
}

/// Whether a module should expose the UserForm Preview tab in the VBA editor.
pub fn has_form_preview(kind: &str, source: &str) -> bool {
    if kind.eq_ignore_ascii_case("document") {
        return false;
    }
    kind.eq_ignore_ascii_case("form") || parse_userform_spec(source).is_some()
}

/// Renders the interactive UserForm Preview pane. When the user clicks a `CommandButton`,
/// `*clicked_handler` is set to `<ButtonName>_Click`.
pub fn show_preview(ui: &mut Ui, module_name: &str, source: &str, values: &mut FormPreviewValues, clicked_handler: &mut Option<String>) {
    let t = Tokens::get(ui.ctx());
    let Some(spec) = parse_form_preview(module_name, source) else {
        egui::Frame::NONE
            .fill(t.window)
            .stroke(Stroke::new(1.0, t.ribbon_border))
            .corner_radius(4.0)
            .inner_margin(12.0)
            .show(ui, |ui| {
                ui.label(egui::RichText::new("No UserForm layout found in this module.").strong().color(t.text));
                ui.add_space(4.0);
                ui.label(
                    egui::RichText::new(
                        "Add a Begin ... End UserForm block with Label, TextBox, CheckBox, ComboBox, ListBox, Frame, or CommandButton controls to preview it here.",
                    )
                    .color(t.text_dim),
                );
            });
        return;
    };

    ui.label(
        egui::RichText::new(format!(
            "Interactive preview for {} ({} control{})",
            spec.name,
            spec.controls.len(),
            if spec.controls.len() == 1 { "" } else { "s" }
        ))
        .font(theme::ui_font(12.0))
        .color(t.text_dim),
    );
    ui.add_space(6.0);

    egui::ScrollArea::vertical().id_salt("vba_userform_preview_scroll").show(ui, |ui| {
        let card_width = ui.available_width().clamp(260.0, 460.0);
        egui::Frame::NONE
            .fill(t.window)
            .stroke(Stroke::new(1.0, t.input_border))
            .corner_radius(6.0)
            .show(ui, |ui| {
                ui.set_width(card_width);
                egui::Frame::NONE.fill(t.ribbon).inner_margin(egui::Margin::symmetric(10, 6)).show(ui, |ui| {
                    ui.horizontal(|ui| {
                        ui.label(egui::RichText::new(&spec.caption).font(theme::ui_bold(13.0)).color(t.text));
                    });
                });
                let sep_rect = ui.available_rect_before_wrap();
                ui.painter().line_segment(
                    [sep_rect.left_top(), egui::pos2(sep_rect.right(), sep_rect.top())],
                    Stroke::new(1.0, t.ribbon_border),
                );
                egui::Frame::NONE.inner_margin(12.0).show(ui, |ui| {
                    render_form_controls(ui, &spec, card_width, values, clicked_handler, &t);
                });
                let outer = ui.min_rect();
                ui.painter().rect_stroke(outer, 6.0, Stroke::new(1.0, t.ribbon_border), StrokeKind::Inside);
            });
    });
}

fn control_items(ctrl: &UserFormControl) -> Vec<String> {
    ctrl.text
        .split(['\n', ';', '|', ','])
        .map(str::trim)
        .filter(|s| !s.is_empty())
        .map(str::to_string)
        .collect()
}

fn render_form_controls(
    ui: &mut Ui,
    spec: &UserFormSpec,
    card_width: f32,
    values: &mut FormPreviewValues,
    clicked_handler: &mut Option<String>,
    t: &Tokens,
) {
    if spec.controls.is_empty() {
        ui.label(egui::RichText::new("This UserForm has no controls yet.").italics().color(t.text_dim));
        return;
    }
    let mut buttons: Vec<(&str, &str)> = Vec::new();
    let mut idx = 0usize;
    while idx < spec.controls.len() {
        let ctrl = &spec.controls[idx];
        match ctrl.kind {
            UserFormControlKind::Frame => {
                let caption = if ctrl.caption.is_empty() { ctrl.name.as_str() } else { ctrl.caption.as_str() };
                let start = idx + 1;
                let mut end = start;
                while end < spec.controls.len()
                    && !matches!(spec.controls[end].kind, UserFormControlKind::Frame | UserFormControlKind::CommandButton)
                {
                    end += 1;
                }
                render_frame_group(ui, &spec.name, caption, &spec.controls[start..end], card_width, values, t);
                idx = end;
            }
            UserFormControlKind::CommandButton => {
                buttons.push((ctrl.name.as_str(), ctrl.caption.as_str()));
                idx += 1;
            }
            UserFormControlKind::Label
            | UserFormControlKind::TextBox
            | UserFormControlKind::CheckBox
            | UserFormControlKind::ComboBox
            | UserFormControlKind::ListBox => {
                render_single_control(ui, &spec.name, ctrl, (card_width - 28.0).max(160.0), values, t);
                idx += 1;
            }
        }
    }
    if !buttons.is_empty() {
        ui.add_space(6.0);
        ui.horizontal_wrapped(|ui| {
            for (name, caption) in buttons {
                let handler = format!("{name}_Click");
                let resp = ui.add(egui::Button::new(caption).min_size(vec2(96.0, 26.0))).on_hover_text(format!("Invoke {handler}"));
                if resp.clicked() {
                    *clicked_handler = Some(handler);
                }
            }
        });
    }
}

fn render_frame_group(
    ui: &mut Ui,
    form_name: &str,
    caption: &str,
    children: &[UserFormControl],
    card_width: f32,
    values: &mut FormPreviewValues,
    t: &Tokens,
) {
    let inner_width = (card_width - 44.0).max(148.0);
    egui::Frame::NONE
        .fill(t.ribbon)
        .stroke(Stroke::new(1.0, t.input_border))
        .corner_radius(4.0)
        .inner_margin(8.0)
        .show(ui, |ui| {
            ui.set_min_width(inner_width);
            ui.label(egui::RichText::new(caption).font(theme::ui_bold(12.0)).color(t.text));
            if !children.is_empty() {
                ui.add_space(4.0);
                for child in children {
                    render_single_control(ui, form_name, child, inner_width, values, t);
                }
            }
        });
    ui.add_space(6.0);
}

fn render_single_control(
    ui: &mut Ui,
    form_name: &str,
    ctrl: &UserFormControl,
    field_width: f32,
    values: &mut FormPreviewValues,
    t: &Tokens,
) {
    match ctrl.kind {
        UserFormControlKind::Label => {
            ui.label(egui::RichText::new(&ctrl.caption).color(t.text));
            ui.add_space(4.0);
        }
        UserFormControlKind::TextBox => {
            let buf = values.texts.entry(ctrl.name.clone()).or_insert_with(|| ctrl.text.clone());
            let _ = ui
                .add(
                    egui::TextEdit::singleline(buf)
                        .desired_width(field_width)
                        .id_salt(("vba_form_tb", form_name, &ctrl.name)),
                )
                .accessible_name(&ctrl.name);
            ui.add_space(6.0);
        }
        UserFormControlKind::CheckBox => {
            let state = values.checks.entry(ctrl.name.clone()).or_insert(ctrl.checked);
            ui.checkbox(state, ctrl.caption.as_str());
            ui.add_space(6.0);
        }
        UserFormControlKind::ComboBox => {
            render_combo_box(ui, form_name, ctrl, field_width, values, t);
            ui.add_space(6.0);
        }
        UserFormControlKind::ListBox => {
            render_list_box(ui, form_name, ctrl, field_width, values, t);
            ui.add_space(6.0);
        }
        UserFormControlKind::Frame | UserFormControlKind::CommandButton => {}
    }
}

fn render_combo_box(
    ui: &mut Ui,
    form_name: &str,
    ctrl: &UserFormControl,
    field_width: f32,
    values: &mut FormPreviewValues,
    t: &Tokens,
) {
    if !ctrl.caption.is_empty() {
        ui.label(egui::RichText::new(&ctrl.caption).font(theme::ui_font(12.0)).color(t.text_dim));
    }
    let items = control_items(ctrl);
    let selected = values
        .texts
        .entry(ctrl.name.clone())
        .or_insert_with(|| items.first().cloned().unwrap_or_else(|| ctrl.text.clone()));
    let display = if selected.is_empty() { ctrl.name.as_str() } else { selected.as_str() };
    let a11y_name = if ctrl.caption.is_empty() { ctrl.name.as_str() } else { ctrl.caption.as_str() };
    let _ = egui::ComboBox::from_id_salt(("vba_form_combo", form_name, &ctrl.name))
        .width(field_width)
        .selected_text(display)
        .show_ui(ui, |ui| {
            if items.is_empty() {
                ui.label(egui::RichText::new("No items").italics().color(t.text_dim));
            } else {
                for item in &items {
                    ui.selectable_value(selected, item.clone(), item);
                }
            }
        })
        .response
        .accessible_name(a11y_name);
}

fn render_list_box(
    ui: &mut Ui,
    form_name: &str,
    ctrl: &UserFormControl,
    field_width: f32,
    values: &mut FormPreviewValues,
    t: &Tokens,
) {
    if !ctrl.caption.is_empty() {
        ui.label(egui::RichText::new(&ctrl.caption).font(theme::ui_font(12.0)).color(t.text_dim));
    }
    let items = control_items(ctrl);
    let selected = values
        .texts
        .entry(ctrl.name.clone())
        .or_insert_with(|| items.first().cloned().unwrap_or_default());
    egui::Frame::NONE
        .fill(t.input_bg)
        .stroke(Stroke::new(1.0, t.input_border))
        .corner_radius(3.0)
        .inner_margin(4.0)
        .show(ui, |ui| {
            let list_w = (field_width - 8.0).max(140.0);
            ui.set_min_width(list_w);
            egui::ScrollArea::vertical()
                .id_salt(("vba_form_list", form_name, &ctrl.name))
                .max_height(84.0)
                .show(ui, |ui| {
                    if items.is_empty() {
                        ui.label(egui::RichText::new(format!("{} (empty)", ctrl.name)).italics().color(t.text_dim));
                    } else {
                        for item in &items {
                            let is_selected = *selected == *item;
                            if ui
                                .add(egui::Button::selectable(is_selected, item.as_str()).min_size(vec2((list_w - 4.0).max(136.0), 20.0)))
                                .clicked()
                            {
                                *selected = item.clone();
                            }
                        }
                    }
                });
        });
}
