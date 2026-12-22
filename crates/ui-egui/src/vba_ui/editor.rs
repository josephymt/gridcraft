//! VBA Module Viewer / Editor modal window with syntax-highlighted source editing,
//! module creation, Sub runner, interactive UserForm preview, and Immediate / Output pane.

use std::collections::VecDeque;

use egui::{Align, FontFamily, FontId, Id, Layout, RichText, Stroke, Ui, vec2};
use serde_json::{Value as Json, json};

use crate::SheetApp;
use crate::code_editor::{FieldOptions, Lang, code_field};
use crate::theme::{self, Tokens};
use crate::vba_ui::userform::{FormPreviewValues, has_form_preview, show_preview};
use crate::vba_ui::{VbaFuncEntry, VbaModuleEntry, VbaSubEntry, enable_macros, parse_vba_list, run_vba_sub};

/// Which view is shown in the right pane of the VBA editor.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum VbaEditorTab {
    #[default]
    Code,
    FormPreview,
}

/// State of the open VBA Module Viewer / Editor window.
#[derive(Clone, Debug)]
pub struct VbaEditorState {
    /// Active workbook uid when the editor opened.
    pub doc: u64,
    /// Last workbook revision synchronized from `vba.list`.
    pub revision: u64,
    pub trusted: bool,
    pub modules: Vec<VbaModuleEntry>,
    pub subs: Vec<VbaSubEntry>,
    pub functions: Vec<VbaFuncEntry>,
    /// Currently selected module name.
    pub selected_module: Option<String>,
    /// Currently selected runnable Sub name.
    pub selected_sub: Option<String>,
    /// Editable source text for `selected_module`.
    pub draft_source: String,
    /// Whether `draft_source` has unsaved edits.
    pub dirty: bool,
    /// Right-pane view tab (`Code` or `FormPreview`).
    pub tab: VbaEditorTab,
    /// Inline "+ New Module" draft `(name, kind)`.
    pub new_module: Option<(String, String)>,
    /// Live control values for the UserForm Preview pane.
    pub form_values: FormPreviewValues,
    /// Footer status text (e.g. "Saved Module1").
    pub status: Option<String>,
}

enum EditorAction {
    EnableMacros,
    SaveModule { name: String, kind: String, source: String },
    CreateModule { name: String, kind: String },
    RunSub(String),
}

/// Human-readable kind badge label for a VBA module kind string.
pub fn module_kind_badge(kind: &str) -> &'static str {
    match kind.to_ascii_lowercase().as_str() {
        "document" => "Document",
        "class" => "Class",
        "form" => "Form",
        _ => "Standard",
    }
}

/// Default starter VBA source when creating a new module from the editor.
pub fn starter_source(name: &str, kind: &str) -> String {
    match kind.to_ascii_lowercase().as_str() {
        "form" => format!(
            "Begin MSForms.UserForm {name}\n   Caption = \"{name}\"\n   ClientWidth = 320\n   ClientHeight = 200\n   Begin MSForms.Label lblInfo\n      Caption = \"Enter a value:\"\n   End\n   Begin MSForms.TextBox txtInput\n      Text = \"\"\n   End\n   Begin MSForms.CommandButton btnRun\n      Caption = \"Run\"\n   End\nEnd\nAttribute VB_Name = \"{name}\"\n\nPublic Sub btnRun_Click()\n    MsgBox \"Clicked {name}\"\nEnd Sub\n"
        ),
        "class" => format!("Option Explicit\n' Class module {name}\n"),
        _ => "Option Explicit\n\nPublic Sub Main()\n    ' Write VBA code here\nEnd Sub\n".to_string(),
    }
}

/// Suggests the next unused module name (`Module1`, `Module2`, ...).
fn next_module_name(modules: &[VbaModuleEntry]) -> String {
    let mut n = 1usize;
    loop {
        let candidate = format!("Module{n}");
        if !modules.iter().any(|m| m.name.eq_ignore_ascii_case(&candidate)) {
            return candidate;
        }
        n += 1;
    }
}

/// Loads module/sub/function inventory via `vba.list` (falling back to `Workbook::vba_project`
/// when `vba.list` is unavailable).
fn load_inventory(app: &mut SheetApp) -> (bool, Vec<VbaModuleEntry>, Vec<VbaSubEntry>, Vec<VbaFuncEntry>) {
    if let Ok(val) = app.session.run("vba.list", json!({})) {
        let parsed = parse_vba_list(&val);
        return (parsed.trusted, parsed.modules, parsed.subs, parsed.functions);
    }
    let Some(doc) = app.session.active() else {
        return (false, Vec::new(), Vec::new(), Vec::new());
    };
    let trusted = doc.wb.is_macros_trusted();
    let modules = doc
        .wb
        .vba_project
        .as_ref()
        .map(|proj| {
            proj.modules
                .iter()
                .map(|m| {
                    let kind = if has_form_preview("", &m.source) {
                        "form".to_string()
                    } else if m.kind == gridcraft_engine::vba::ModuleKind::Document {
                        "document".to_string()
                    } else {
                        "standard".to_string()
                    };
                    VbaModuleEntry { name: m.name.clone(), kind, source: m.source.clone() }
                })
                .collect()
        })
        .unwrap_or_default();
    (trusted, modules, Vec::new(), Vec::new())
}

/// Opens the VBA Module Viewer / Editor window for the active workbook, optionally focusing `module`.
pub fn open(app: &mut SheetApp, module: Option<&str>) {
    let Some(doc) = app.session.active() else { return };
    let doc_uid = doc.uid;
    let revision = doc.revision;
    let (trusted, modules, subs, functions) = load_inventory(app);
    let selected = module
        .and_then(|wanted| modules.iter().find(|m| m.name.eq_ignore_ascii_case(wanted)))
        .or_else(|| modules.first());
    let selected_module = selected.map(|m| m.name.clone());
    let draft_source = selected.map(|m| m.source.clone()).unwrap_or_default();
    let selected_sub = selected_module
        .as_deref()
        .and_then(|m| subs.iter().find(|s| s.module.eq_ignore_ascii_case(m)))
        .or_else(|| subs.first())
        .map(|s| s.name.clone());
    app.vba.editor = Some(VbaEditorState {
        doc: doc_uid,
        revision,
        trusted,
        modules,
        subs,
        functions,
        selected_module,
        selected_sub,
        draft_source,
        dirty: false,
        tab: VbaEditorTab::Code,
        new_module: None,
        form_values: FormPreviewValues::default(),
        status: None,
    });
}

/// Refreshes the editor inventory from the engine when the workbook revision changes.
fn refresh_if_needed(app: &mut SheetApp, ed: &mut VbaEditorState, force: bool) {
    let Some(doc) = app.session.active() else { return };
    let rev = doc.revision;
    let trusted_now = doc.wb.is_macros_trusted();
    if !force && ed.revision == rev && ed.trusted == trusted_now {
        return;
    }
    let (trusted, modules, subs, functions) = load_inventory(app);
    ed.revision = rev;
    ed.trusted = trusted;
    ed.modules = modules;
    ed.subs = subs;
    ed.functions = functions;
    if !ed.dirty {
        if let Some(sel_name) = ed.selected_module.clone()
            && let Some(m) = ed.modules.iter().find(|m| m.name.eq_ignore_ascii_case(&sel_name))
        {
            ed.draft_source = m.source.clone();
        } else if let Some(first) = ed.modules.first() {
            ed.selected_module = Some(first.name.clone());
            ed.draft_source = first.source.clone();
        }
    }
    if ed.selected_sub.as_deref().is_none_or(|sub| !ed.subs.iter().any(|s| s.name.eq_ignore_ascii_case(sub))) {
        ed.selected_sub = ed
            .selected_module
            .as_deref()
            .and_then(|m| ed.subs.iter().find(|s| s.module.eq_ignore_ascii_case(m)))
            .or_else(|| ed.subs.first())
            .map(|s| s.name.clone());
    }
}

fn select_module(ed: &mut VbaEditorState, name: &str) {
    if let Some(m) = ed.modules.iter().find(|m| m.name.eq_ignore_ascii_case(name)).cloned() {
        ed.selected_module = Some(m.name.clone());
        ed.draft_source = m.source.clone();
        ed.dirty = false;
        if !has_form_preview(&m.kind, &m.source) {
            ed.tab = VbaEditorTab::Code;
        }
        ed.selected_sub = ed
            .subs
            .iter()
            .find(|s| s.module.eq_ignore_ascii_case(&m.name))
            .or_else(|| ed.subs.first())
            .map(|s| s.name.clone());
    }
}

/// Draws the VBA Module Viewer / Editor modal window when open.
pub fn show(app: &mut SheetApp, ctx: &egui::Context) {
    let Some(mut ed) = app.vba.editor.take() else { return };
    if app.session.active().is_none_or(|d| d.uid != ed.doc) {
        return;
    }
    refresh_if_needed(app, &mut ed, false);

    let mut open = true;
    let mut action: Option<EditorAction> = None;
    let mut clear_output = false;
    let title = app.ui.language.tr("VBA Project Editor");
    let window = egui::Window::new(title)
        .id(Id::unique("gridcraft.vba_editor"))
        .collapsible(false)
        .resizable(true)
        .default_size(vec2(780.0, 560.0))
        .min_size(vec2(520.0, 400.0))
        .open(&mut open);

    window.show(ctx, |ui| {
        let t = Tokens::get(ui.ctx());
        draw_toolbar(ui, &mut ed, &mut action, &t);
        ui.separator();
        ui.add_space(4.0);
        let body_h = (ui.available_height() - 168.0).max(160.0);
        ui.allocate_ui_with_layout(vec2(ui.available_width(), body_h), Layout::left_to_right(Align::Min), |ui| {
            ui.set_max_height(body_h);
            ui.vertical(|ui| {
                ui.set_width(210.0);
                ui.set_max_height(body_h);
                draw_sidebar(ui, &mut ed, &mut action, body_h, &t);
            });
            ui.separator();
            ui.vertical(|ui| {
                ui.set_min_height(body_h);
                ui.set_max_height(body_h);
                draw_right_pane(ui, &mut ed, &mut action, body_h, &t);
            });
        });
        ui.add_space(4.0);
        ui.separator();
        draw_output_pane(ui, &app.vba.debug_output, app.vba.last_run_summary.as_deref(), &mut clear_output, &t);
        ui.add_space(4.0);
        ui.separator();
        draw_footer(ui, &ed, &t);
    });

    if clear_output {
        app.vba.clear_debug_output();
    }
    if !open {
        return;
    }
    if let Some(act) = action {
        apply_action(app, &mut ed, act);
    }
    app.vba.editor = Some(ed);
}

fn draw_toolbar(ui: &mut Ui, ed: &mut VbaEditorState, action: &mut Option<EditorAction>, t: &Tokens) {
    let current_kind = ed
        .selected_module
        .as_deref()
        .and_then(|n| ed.modules.iter().find(|m| m.name.eq_ignore_ascii_case(n)))
        .map(|m| m.kind.clone())
        .unwrap_or_else(|| "standard".to_string());
    let form_eligible = has_form_preview(&current_kind, &ed.draft_source);

    ui.horizontal_wrapped(|ui| {
        if ed.trusted {
            ui.label(RichText::new("Macros enabled").font(theme::ui_bold(12.0)).color(t.accent));
        } else {
            ui.label(RichText::new("Macros disabled").font(theme::ui_bold(12.0)).color(t.danger));
            if ui.button("Enable Macros").clicked() {
                *action = Some(EditorAction::EnableMacros);
            }
        }
        ui.separator();
        if form_eligible {
            ui.selectable_value(&mut ed.tab, VbaEditorTab::Code, "Code");
            ui.selectable_value(&mut ed.tab, VbaEditorTab::FormPreview, "Form Preview");
            ui.separator();
        } else {
            ed.tab = VbaEditorTab::Code;
        }
        let has_mod = ed.selected_module.is_some();
        let save_label = if ed.dirty { "Save Module *" } else { "Save Module" };
        if ui.add_enabled(has_mod, egui::Button::new(save_label)).clicked()
            && let Some(name) = ed.selected_module.clone()
        {
            *action = Some(EditorAction::SaveModule { name, kind: current_kind, source: ed.draft_source.clone() });
        }
        let can_run = ed.selected_sub.is_some();
        if ui.add_enabled(can_run, egui::Button::new("Run Sub")).clicked()
            && let Some(sub_name) = ed.selected_sub.clone()
        {
            *action = Some(EditorAction::RunSub(sub_name));
        }
    });
}

fn draw_sidebar(ui: &mut Ui, ed: &mut VbaEditorState, action: &mut Option<EditorAction>, body_h: f32, t: &Tokens) {
    let mod_max_h = ((body_h - 68.0) * 0.5).clamp(64.0, 145.0);
    let sub_max_h = ((body_h - 68.0) * 0.45).clamp(56.0, 120.0);
    ui.horizontal(|ui| {
        ui.label(RichText::new("Modules").strong().color(t.text));
        ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
            if ui.button("+ New Module").clicked() {
                let suggested = next_module_name(&ed.modules);
                ed.new_module = Some((suggested, "standard".to_string()));
            }
        });
    });
    if ed.new_module.is_some() {
        draw_new_module_form(ui, ed, action, t);
    }
    ui.add_space(4.0);
    let mut picked_module: Option<String> = None;
    egui::Frame::NONE
        .fill(t.input_bg)
        .stroke(Stroke::new(1.0, t.input_border))
        .corner_radius(3.0)
        .inner_margin(4.0)
        .show(ui, |ui| {
            egui::ScrollArea::vertical().id_salt("vba_modules_scroll").max_height(mod_max_h).show(ui, |ui| {
                if ed.modules.is_empty() {
                    ui.label(RichText::new("No VBA modules yet.").italics().color(t.text_dim));
                }
                for m in &ed.modules {
                    let selected = ed.selected_module.as_deref().is_some_and(|s| s.eq_ignore_ascii_case(&m.name));
                    let label = format!("{}  [{}]", m.name, module_kind_badge(&m.kind));
                    if ui.add(egui::Button::selectable(selected, label).min_size(vec2(194.0, 22.0))).clicked() {
                        picked_module = Some(m.name.clone());
                    }
                }
            });
        });
    if let Some(name) = picked_module {
        select_module(ed, &name);
    }

    ui.add_space(8.0);
    draw_subs_section(ui, ed, action, sub_max_h, t);
}

fn draw_new_module_form(ui: &mut Ui, ed: &mut VbaEditorState, action: &mut Option<EditorAction>, t: &Tokens) {
    let Some((mut name, mut kind)) = ed.new_module.clone() else { return };
    let mut cancel = false;
    let mut create = false;
    ui.add_space(4.0);
    egui::Frame::NONE
        .fill(t.window)
        .stroke(Stroke::new(1.0, t.input_border))
        .corner_radius(3.0)
        .inner_margin(6.0)
        .show(ui, |ui| {
            let lbl = ui.label(RichText::new("Module name:").font(theme::ui_font(12.0)));
            ui.add(egui::TextEdit::singleline(&mut name).desired_width(185.0).id_salt("vba_new_mod_name")).labelled_by(lbl.id);
            ui.add_space(4.0);
            ui.horizontal(|ui| {
                for (val, label) in [("standard", "Standard"), ("class", "Class"), ("form", "Form")] {
                    if ui.selectable_label(kind == val, label).clicked() {
                        kind = val.to_string();
                    }
                }
            });
            ui.add_space(4.0);
            ui.horizontal(|ui| {
                let valid = !name.trim().is_empty();
                if ui.add_enabled(valid, egui::Button::new("Create")).clicked() {
                    create = true;
                }
                if ui.button("Cancel").clicked() {
                    cancel = true;
                }
            });
        });
    if create {
        *action = Some(EditorAction::CreateModule { name: name.trim().to_string(), kind });
        ed.new_module = None;
    } else if cancel {
        ed.new_module = None;
    } else {
        ed.new_module = Some((name, kind));
    }
}

fn draw_subs_section(ui: &mut Ui, ed: &mut VbaEditorState, action: &mut Option<EditorAction>, max_h: f32, t: &Tokens) {
    ui.label(RichText::new("Runnable Subs").strong().color(t.text));
    ui.add_space(4.0);
    let mod_subs: Vec<VbaSubEntry> = match ed.selected_module.as_deref() {
        Some(m) => {
            let filtered: Vec<VbaSubEntry> = ed.subs.iter().filter(|s| s.module.eq_ignore_ascii_case(m)).cloned().collect();
            if filtered.is_empty() { ed.subs.clone() } else { filtered }
        }
        None => ed.subs.clone(),
    };
    egui::Frame::NONE
        .fill(t.input_bg)
        .stroke(Stroke::new(1.0, t.input_border))
        .corner_radius(3.0)
        .inner_margin(4.0)
        .show(ui, |ui| {
            egui::ScrollArea::vertical().id_salt("vba_subs_scroll").max_height(max_h).show(ui, |ui| {
                if mod_subs.is_empty() {
                    ui.label(RichText::new("No public Subs found.").italics().color(t.text_dim));
                }
                for sub in &mod_subs {
                    let selected = ed.selected_sub.as_deref().is_some_and(|s| s.eq_ignore_ascii_case(&sub.name));
                    let label = format!("{}  ({})", sub.name, sub.module);
                    let resp = ui.add(egui::Button::selectable(selected, label).min_size(vec2(194.0, 22.0)));
                    if resp.clicked() {
                        ed.selected_sub = Some(sub.name.clone());
                    }
                    if resp.double_clicked() {
                        ed.selected_sub = Some(sub.name.clone());
                        *action = Some(EditorAction::RunSub(sub.name.clone()));
                    }
                }
            });
        });

    if !ed.functions.is_empty() {
        ui.add_space(6.0);
        ui.label(RichText::new(format!("Worksheet UDFs ({})", ed.functions.len())).font(theme::ui_font(12.0)).color(t.text_dim));
        egui::ScrollArea::vertical().id_salt("vba_funcs_scroll").max_height(60.0).show(ui, |ui| {
            for f in &ed.functions {
                ui.label(RichText::new(format!("={}() · {}", f.name, f.module)).font(theme::ui_font(11.5)).color(t.text_dim));
            }
        });
    }
}

fn draw_right_pane(ui: &mut Ui, ed: &mut VbaEditorState, action: &mut Option<EditorAction>, body_h: f32, t: &Tokens) {
    let Some(mod_name) = ed.selected_module.clone() else {
        egui::Frame::NONE
            .fill(t.window)
            .stroke(Stroke::new(1.0, t.ribbon_border))
            .corner_radius(4.0)
            .inner_margin(16.0)
            .show(ui, |ui| {
                ui.label(RichText::new("No VBA module selected.").strong().color(t.text));
                ui.add_space(4.0);
                ui.label(RichText::new("Use \"+ New Module\" to add a VBA module to this workbook.").color(t.text_dim));
            });
        return;
    };

    match ed.tab {
        VbaEditorTab::Code => {
            let max_h = (body_h - 14.0).max(160.0);
            egui::Frame::NONE
                .fill(t.input_bg)
                .stroke(Stroke::new(1.0, t.input_border))
                .corner_radius(4.0)
                .inner_margin(6.0)
                .show(ui, |ui| {
                    let mut options = FieldOptions::new(Lang::Vba);
                    options.max_height = max_h;
                    options.name = "VBA module source code";
                    let out = code_field(ui, Id::unique("gridcraft.vba_code_editor").with(&mod_name), &mut ed.draft_source, &options);
                    if out.response.changed() {
                        ed.dirty = true;
                        ed.status = Some("Unsaved changes".to_string());
                    }
                });
        }
        VbaEditorTab::FormPreview => {
            let mut clicked_handler: Option<String> = None;
            show_preview(ui, &mod_name, &ed.draft_source, &mut ed.form_values, &mut clicked_handler);
            if let Some(handler) = clicked_handler {
                *action = Some(EditorAction::RunSub(handler));
            }
        }
    }
}

fn draw_output_pane(
    ui: &mut Ui,
    lines: &VecDeque<String>,
    last_run_summary: Option<&str>,
    clear_output: &mut bool,
    t: &Tokens,
) {
    ui.horizontal(|ui| {
        ui.label(RichText::new("Output (Immediate)").strong().color(t.text));
        if let Some(summary) = last_run_summary {
            ui.label(RichText::new(format!("· {summary}")).font(theme::ui_font(12.0)).color(t.text_dim));
        }
        ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
            let has_output = !lines.is_empty() || last_run_summary.is_some();
            if ui
                .add_enabled(has_output, egui::Button::new("Clear"))
                .accessible_name("Clear Immediate output")
                .on_hover_text("Clear Immediate output")
                .clicked()
            {
                *clear_output = true;
            }
        });
    });
    ui.add_space(3.0);
    egui::Frame::NONE
        .fill(t.input_bg)
        .stroke(Stroke::new(1.0, t.input_border))
        .corner_radius(3.0)
        .inner_margin(6.0)
        .show(ui, |ui| {
            ui.set_min_width(ui.available_width());
            egui::ScrollArea::vertical()
                .id_salt("vba_immediate_output_scroll")
                .max_height(88.0)
                .stick_to_bottom(true)
                .show(ui, |ui| {
                    ui.set_min_width(ui.available_width());
                    ui.set_min_height(56.0);
                    if lines.is_empty() {
                        ui.label(RichText::new("No Debug.Print output yet.").italics().color(t.text_dim));
                    } else {
                        let mono = FontId::new(12.0, FontFamily::Name(theme::MONO.into()));
                        for line in lines {
                            ui.label(RichText::new(line).font(mono.clone()).color(t.text));
                        }
                    }
                });
        });
}

fn draw_footer(ui: &mut Ui, ed: &VbaEditorState, t: &Tokens) {
    ui.horizontal(|ui| {
        if let Some(status) = &ed.status {
            ui.label(RichText::new(status).font(theme::ui_font(12.0)).color(t.text_dim));
        } else if let Some(name) = &ed.selected_module {
            ui.label(RichText::new(format!("Module: {name}")).font(theme::ui_font(12.0)).color(t.text_dim));
        }
        ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
            let lines = ed.draft_source.lines().count().max(1);
            ui.label(RichText::new(format!("{lines} line{}", if lines == 1 { "" } else { "s" })).font(theme::ui_font(12.0)).color(t.text_dim));
        });
    });
}

fn apply_action(app: &mut SheetApp, ed: &mut VbaEditorState, action: EditorAction) {
    match action {
        EditorAction::EnableMacros => {
            if enable_macros(app) {
                ed.status = Some("VBA macros enabled".to_string());
                refresh_if_needed(app, ed, true);
            }
        }
        EditorAction::SaveModule { name, kind, source } => {
            match save_module_cmd(app, &name, &kind, &source) {
                Ok(()) => {
                    ed.dirty = false;
                    ed.status = Some(format!("Saved {name}"));
                    refresh_if_needed(app, ed, true);
                }
                Err(err) => {
                    ed.status = Some(format!("Save failed: {err}"));
                    app.message = Some(("Save VBA Module".into(), crate::clean_error(&err)));
                }
            }
        }
        EditorAction::CreateModule { name, kind } => {
            let source = starter_source(&name, &kind);
            match save_module_cmd(app, &name, &kind, &source) {
                Ok(()) => {
                    ed.selected_module = Some(name.clone());
                    ed.draft_source = source;
                    ed.dirty = false;
                    ed.tab = if kind.eq_ignore_ascii_case("form") { VbaEditorTab::FormPreview } else { VbaEditorTab::Code };
                    ed.status = Some(format!("Created {name}"));
                    refresh_if_needed(app, ed, true);
                }
                Err(err) => {
                    ed.status = Some(format!("Create failed: {err}"));
                    app.message = Some(("New VBA Module".into(), crate::clean_error(&err)));
                }
            }
        }
        EditorAction::RunSub(sub_name) => {
            run_vba_sub(app, &sub_name, Vec::new());
            refresh_if_needed(app, ed, true);
        }
    }
}

fn save_module_cmd(app: &mut SheetApp, name: &str, kind: &str, source: &str) -> Result<(), String> {
    let params: Json = json!({
        "name": name,
        "source": source,
        "kind": kind,
    });
    app.run("vba.setModule", params).map(|_| ())
}
