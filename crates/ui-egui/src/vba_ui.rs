//! VBA macro UI: the Excel-style Enable Macros security trust bar, `MsgBox` and `InputBox`
//! modal queues, the VBA Module Viewer / Editor modal, and basic UserForm preview.
//!
//! All workbook mutations route through the engine's `vba.*` commands (`vba.trust`, `vba.list`,
//! `vba.run`, `vba.setModule`).

use std::collections::{HashSet, VecDeque};

use egui::{Align, Align2, Id, Layout, RichText, Sense, Stroke, StrokeKind, Ui, vec2};
use gridcraft_engine::model::MacroTrust;
use serde_json::{Value as Json, json};

use crate::SheetApp;
use crate::icons::Icon;
use crate::theme::{self, Tokens};
use crate::widgets::icon_button;

pub mod editor;
pub mod userform;

pub use editor::{VbaEditorState, VbaEditorTab, module_kind_badge};
pub use userform::{
    FormPreviewValues, UserFormControl, UserFormControlKind, UserFormSpec, has_form_preview, parse_form_preview, parse_userform_spec,
};

/// VBA `MsgBox` return code constants.
pub const VB_OK: i64 = 1;
pub const VB_CANCEL: i64 = 2;
pub const VB_ABORT: i64 = 3;
pub const VB_RETRY: i64 = 4;
pub const VB_IGNORE: i64 = 5;
pub const VB_YES: i64 = 6;
pub const VB_NO: i64 = 7;

/// Describes the trust banner prompt state for a workbook carrying VBA macros.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct VbaTrustPrompt {
    pub has_vba: bool,
    pub trust: MacroTrust,
    pub module_count: usize,
}

/// Summary of a VBA module returned by `vba.list`.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct VbaModuleEntry {
    pub name: String,
    pub kind: String,
    pub source: String,
}

/// Summary of a runnable public VBA `Sub` returned by `vba.list`.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct VbaSubEntry {
    pub name: String,
    pub module: String,
}

/// Summary of a VBA `Function` (UDF) returned by `vba.list`.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct VbaFuncEntry {
    pub name: String,
    pub module: String,
    pub min_args: u64,
    pub max_args: u64,
}

/// Parsed response from the `vba.list` engine command.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct VbaListData {
    pub has_project: bool,
    pub trusted: bool,
    pub modules: Vec<VbaModuleEntry>,
    pub subs: Vec<VbaSubEntry>,
    pub functions: Vec<VbaFuncEntry>,
}

/// A queued VBA `MsgBox` dialog produced by `vba.run` or `vba.trust`.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct VbaMsgBox {
    pub title: String,
    pub prompt: String,
    pub buttons: i64,
}

/// Icon kind decoded from the VBA `MsgBox` `buttons` bitfield (`buttons & 0x70`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum MsgBoxIcon {
    None,
    Critical,
    Question,
    Exclamation,
    Information,
}

/// Active VBA `InputBox` prompt state: collects user input strings and re-runs a VBA `Sub`.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct VbaInputBox {
    pub doc: u64,
    pub sub_name: String,
    pub title: String,
    pub prompt: String,
    pub value: String,
    pub collected: Vec<String>,
    pub remaining_prompts: Vec<String>,
    pub focus_requested: bool,
}

/// Maximum number of `Debug.Print` lines retained in the Immediate / Output pane.
pub const MAX_DEBUG_OUTPUT_LINES: usize = 200;

/// Window-local VBA UI state kept on [`SheetApp`] (and swapped per window in `WindowUi`).
#[derive(Clone, Debug, Default)]
pub struct VbaUiState {
    /// Workbook `DocState::uid`s whose top security warning bar was dismissed by the user.
    pub dismissed_trust_docs: HashSet<u64>,
    /// Queued VBA `MsgBox` modals displayed sequentially.
    pub msg_queue: VecDeque<VbaMsgBox>,
    /// Return code (`VB_OK`, `VB_YES`, `VB_NO`, `VB_CANCEL`, ...) from the last dismissed `MsgBox`.
    pub last_msgbox_result: Option<i64>,
    /// Active `InputBox` modal prompting for input strings to pass to `vba.run`.
    pub input_box: Option<VbaInputBox>,
    /// Open VBA Module Viewer / Editor modal state.
    pub editor: Option<VbaEditorState>,
    /// Captured `Debug.Print` output lines shown in the Immediate / Output pane.
    pub debug_output: VecDeque<String>,
    /// Summary of the most recent VBA execution (procedure name and instruction count).
    pub last_run_summary: Option<String>,
}

impl VbaUiState {
    /// Whether any VBA modal or editor window currently owns focus / input.
    pub fn has_modal(&self) -> bool {
        !self.msg_queue.is_empty() || self.input_box.is_some() || self.editor.is_some()
    }

    /// Whether the security warning trust bar has been dismissed for workbook `doc_uid`.
    pub fn is_trust_bar_dismissed(&self, doc_uid: u64) -> bool {
        self.dismissed_trust_docs.contains(&doc_uid)
    }

    /// Dismisses the security warning trust bar for workbook `doc_uid`.
    pub fn dismiss_trust_bar(&mut self, doc_uid: u64) {
        self.dismissed_trust_docs.insert(doc_uid);
    }

    /// Queues a `MsgBox` dialog for display.
    pub fn push_msgbox(&mut self, msg: VbaMsgBox) {
        self.msg_queue.push_back(msg);
    }

    /// Appends a single `Debug.Print` line to the bounded Immediate output buffer.
    pub fn push_debug_line(&mut self, line: String) {
        while self.debug_output.len() >= MAX_DEBUG_OUTPUT_LINES {
            self.debug_output.pop_front();
        }
        self.debug_output.push_back(line);
    }

    /// Appends multiple `Debug.Print` lines to the bounded Immediate output buffer.
    pub fn append_debug_output<I>(&mut self, lines: I) -> usize
    where
        I: IntoIterator<Item = String>,
    {
        let mut count = 0usize;
        for line in lines {
            self.push_debug_line(line);
            count += 1;
        }
        count
    }

    /// Clears captured Immediate output lines and the last run summary.
    pub fn clear_debug_output(&mut self) {
        self.debug_output.clear();
        self.last_run_summary = None;
    }

    /// Opens an `InputBox` modal to collect input for `sub_name` on workbook `doc`.
    pub fn open_input_box(&mut self, doc: u64, sub_name: String, title: String, prompts: Vec<String>, collected: Vec<String>) {
        let mut iter = prompts.into_iter();
        let Some(first) = iter.next() else { return };
        self.input_box = Some(VbaInputBox {
            doc,
            sub_name,
            title,
            prompt: first,
            value: String::new(),
            collected,
            remaining_prompts: iter.collect(),
            focus_requested: true,
        });
    }
}

/// Inspects whether the active workbook carries a VBA project and its current trust state.
pub fn inspect_trust_prompt(app: &SheetApp) -> Option<VbaTrustPrompt> {
    let doc = app.session.active()?;
    let vba = doc.wb.vba_project.as_ref()?;
    Some(VbaTrustPrompt { has_vba: true, trust: doc.wb.macro_trust, module_count: vba.modules.len() })
}

/// Decodes button labels and VBA return codes from a `MsgBox` `buttons` flag (`buttons & 0x0F`).
pub fn msgbox_buttons(buttons: i64) -> &'static [(&'static str, i64)] {
    match buttons & 0x0F {
        1 => &[("OK", VB_OK), ("Cancel", VB_CANCEL)],
        2 => &[("Abort", VB_ABORT), ("Retry", VB_RETRY), ("Ignore", VB_IGNORE)],
        3 => &[("Yes", VB_YES), ("No", VB_NO), ("Cancel", VB_CANCEL)],
        4 => &[("Yes", VB_YES), ("No", VB_NO)],
        5 => &[("Retry", VB_RETRY), ("Cancel", VB_CANCEL)],
        _ => &[("OK", VB_OK)],
    }
}

/// Decodes the icon kind from a `MsgBox` `buttons` flag (`buttons & 0x70`).
pub fn msgbox_icon(buttons: i64) -> MsgBoxIcon {
    match buttons & 0x70 {
        16 => MsgBoxIcon::Critical,
        32 => MsgBoxIcon::Question,
        48 => MsgBoxIcon::Exclamation,
        64 => MsgBoxIcon::Information,
        _ => MsgBoxIcon::None,
    }
}

/// Parses the `messages` array returned by `vba.run` or `vba.trust`.
pub fn parse_vba_messages(val: &Json) -> Vec<VbaMsgBox> {
    let Some(arr) = val.get("messages").and_then(Json::as_array) else {
        return Vec::new();
    };
    arr.iter()
        .filter_map(|item| {
            let prompt = item.get("prompt").and_then(Json::as_str)?.to_string();
            let title = item.get("title").and_then(Json::as_str).unwrap_or("").to_string();
            let buttons = item.get("buttons").and_then(Json::as_i64).unwrap_or(0);
            Some(VbaMsgBox { title, prompt, buttons })
        })
        .collect()
}

/// Parses the JSON payload returned by `vba.list`.
pub fn parse_vba_list(val: &Json) -> VbaListData {
    let has_project = val.get("hasProject").and_then(Json::as_bool).unwrap_or(false);
    let trusted = val.get("trusted").and_then(Json::as_bool).unwrap_or(false);
    let modules = val
        .get("modules")
        .and_then(Json::as_array)
        .map(|arr| {
            arr.iter()
                .filter_map(|m| {
                    let name = m.get("name").and_then(Json::as_str)?.to_string();
                    let kind = m.get("kind").and_then(Json::as_str).unwrap_or("standard").to_string();
                    let source = m.get("source").and_then(Json::as_str).unwrap_or("").to_string();
                    Some(VbaModuleEntry { name, kind, source })
                })
                .collect()
        })
        .unwrap_or_default();
    let subs = val
        .get("subs")
        .and_then(Json::as_array)
        .map(|arr| {
            arr.iter()
                .filter_map(|s| {
                    let name = s.get("name").and_then(Json::as_str)?.to_string();
                    let module = s.get("module").and_then(Json::as_str).unwrap_or("").to_string();
                    Some(VbaSubEntry { name, module })
                })
                .collect()
        })
        .unwrap_or_default();
    let functions = val
        .get("functions")
        .and_then(Json::as_array)
        .map(|arr| {
            arr.iter()
                .filter_map(|f| {
                    let name = f.get("name").and_then(Json::as_str)?.to_string();
                    let module = f.get("module").and_then(Json::as_str).unwrap_or("").to_string();
                    let min_args = f.get("minArgs").and_then(Json::as_u64).unwrap_or(0);
                    let max_args = f.get("maxArgs").and_then(Json::as_u64).unwrap_or(0);
                    Some(VbaFuncEntry { name, module, min_args, max_args })
                })
                .collect()
        })
        .unwrap_or_default();
    VbaListData { has_project, trusted, modules, subs, functions }
}

/// Parses the `debugOutput` string array returned by `vba.run` or `vba.trust`.
pub fn parse_vba_debug_output(val: &Json) -> Vec<String> {
    let Some(arr) = val.get("debugOutput").and_then(Json::as_array) else {
        return Vec::new();
    };
    arr.iter().filter_map(Json::as_str).map(str::to_string).collect()
}

/// Appends any `debugOutput` lines from a `vba.run` / `vba.trust` JSON result into
/// `app.vba.debug_output`.
pub fn capture_debug_output_from_json(app: &mut SheetApp, val: &Json) -> usize {
    let lines = parse_vba_debug_output(val);
    app.vba.append_debug_output(lines)
}

/// Records `app.vba.last_run_summary` from a procedure name and `instructions` count in `val`.
pub fn record_run_summary(app: &mut SheetApp, proc_name: &str, val: &Json) {
    let instructions = val.get("instructions").and_then(Json::as_u64);
    let summary = match (proc_name.trim(), instructions) {
        ("", None) => return,
        ("", Some(n)) => format!("{n} instruction{}", if n == 1 { "" } else { "s" }),
        (name, Some(n)) => format!("{name} ({n} instruction{})", if n == 1 { "" } else { "s" }),
        (name, None) => name.to_string(),
    };
    app.vba.last_run_summary = Some(summary);
}

/// Appends any `messages` from a `vba.run` / `vba.trust` JSON result into `app.vba.msg_queue`.
pub fn enqueue_messages_from_json(app: &mut SheetApp, val: &Json) -> usize {
    let msgs = parse_vba_messages(val);
    let count = msgs.len();
    for msg in msgs {
        app.vba.push_msgbox(msg);
    }
    count
}

/// Processes a successful `vba.trust` response: enqueues any `Workbook_Open` `MsgBox` dialogs,
/// captures any `Debug.Print` lines, and records a summary when startup code ran.
pub fn handle_vba_trust_result(app: &mut SheetApp, val: &Json) -> usize {
    let queued = enqueue_messages_from_json(app, val);
    let printed = capture_debug_output_from_json(app, val);
    let ran_instructions = val.get("instructions").and_then(Json::as_u64).unwrap_or(0);
    if printed > 0 || ran_instructions > 0 {
        record_run_summary(app, "Workbook_Open", val);
    }
    queued
}

/// Runs `vba.trust {"trusted": true}`, enqueues any `Workbook_Open` `MsgBox` dialogs,
/// captures `Debug.Print` lines, and reports feedback. Returns `true` when trust succeeded.
pub fn enable_macros(app: &mut SheetApp) -> bool {
    match app.run("vba.trust", json!({"trusted": true})) {
        Ok(val) => {
            if let Some(uid) = app.session.active().map(|d| d.uid) {
                app.vba.dismissed_trust_docs.remove(&uid);
            }
            let queued = handle_vba_trust_result(app, &val);
            if queued == 0 {
                let text = app.ui.language.tr("VBA macros enabled").to_string();
                app.toast = Some((text, crate::now_ms()));
            }
            true
        }
        Err(err) => {
            app.message = Some(("Enable Macros".into(), crate::clean_error(&err)));
            false
        }
    }
}

/// Executes a VBA `Sub` through `macro_ui::call`, so `"approve: ..."` errors automatically use
/// GridCraft's approval prompt and returned `messages`/`inputPrompts`/`debugOutput` update VBA UI.
pub fn run_vba_sub(app: &mut SheetApp, name: &str, inputs: Vec<String>) {
    let mut params = json!({"name": name});
    if !inputs.is_empty() {
        params["inputs"] = json!(inputs);
    }
    crate::macro_ui::call(app, "Run VBA Macro", "vba.run", params);
}

/// Processes a successful `vba.run` response: triggers `InputBox` collection if more inputs were
/// requested than supplied, otherwise captures `debugOutput` + run summary, queues `MsgBox`
/// dialogs, and posts a completion toast.
pub fn handle_vba_run_result(app: &mut SheetApp, params: &Json, val: &Json) {
    let name = val.get("name").and_then(Json::as_str).or_else(|| params.get("name").and_then(Json::as_str)).unwrap_or_default().to_string();
    let supplied: Vec<String> = params
        .get("inputs")
        .and_then(Json::as_array)
        .map(|arr| arr.iter().filter_map(Json::as_str).map(str::to_string).collect())
        .unwrap_or_default();
    let prompts: Vec<String> = val
        .get("inputPrompts")
        .and_then(Json::as_array)
        .map(|arr| arr.iter().filter_map(Json::as_str).map(str::to_string).collect())
        .unwrap_or_default();

    if prompts.len() > supplied.len() {
        let doc = app.session.active().map_or(0, |d| d.uid);
        let remaining: Vec<String> = prompts.into_iter().skip(supplied.len()).collect();
        let title = if name.is_empty() { "VBA Input".to_string() } else { name };
        app.vba.open_input_box(doc, title.clone(), title, remaining, supplied);
        return;
    }

    capture_debug_output_from_json(app, val);
    record_run_summary(app, &name, val);
    let queued = enqueue_messages_from_json(app, val);
    if queued == 0 && !name.is_empty() {
        let text = format!("Ran VBA macro “{name}”");
        app.toast = Some((text, crate::now_ms()));
    }
}

/// Opens the VBA Module Viewer / Editor modal for the active workbook.
pub fn open_editor(app: &mut SheetApp) {
    editor::open(app, None);
}

/// Opens the VBA Module Viewer / Editor modal focused on a specific module when present.
pub fn open_editor_on_module(app: &mut SheetApp, module: Option<&str>) {
    editor::open(app, module);
}

/// Removes state tied to closed workbooks (dismissed trust bars, open editor, pending InputBox).
pub fn forget_closed_docs(app: &mut SheetApp) {
    let docs = app.session.documents();
    app.vba.dismissed_trust_docs.retain(|uid| docs.iter().any(|d| d.uid == *uid));
    if app.vba.editor.as_ref().is_some_and(|ed| !docs.iter().any(|d| d.uid == ed.doc)) {
        app.vba.editor = None;
    }
    if app.vba.input_box.as_ref().is_some_and(|ib| !docs.iter().any(|d| d.uid == ib.doc)) {
        app.vba.input_box = None;
    }
}

/// Renders the Excel-style dismissible Security Warning bar above the formula bar/grid when the
/// active workbook carries an untrusted VBA project.
pub fn trust_bar(app: &mut SheetApp, ui: &mut Ui) {
    let Some(doc_uid) = app.session.active().and_then(|d| (d.wb.vba_project.is_some() && !d.wb.is_macros_trusted()).then_some(d.uid)) else {
        return;
    };
    if app.vba.is_trust_bar_dismissed(doc_uid) {
        return;
    }
    let t = Tokens::get(ui.ctx());
    let mut do_enable = false;
    let mut do_view = false;
    let mut do_dismiss = false;

    egui::Panel::top("vba_trust_bar")
        .frame(egui::Frame::NONE.fill(t.notice_warn_bg).inner_margin(egui::Margin::symmetric(12, 4)))
        .show(ui, |ui| {
            let bar = ui.max_rect();
            ui.painter().rect_stroke(bar, 0.0, Stroke::new(1.0, t.notice_warn_border), StrokeKind::Inside);
            egui::containers::Sides::new().shrink_left().wrap().show(
                ui,
                |ui| {
                    let (r, _) = ui.allocate_exact_size(vec2(18.0, 18.0), Sense::hover());
                    ui.painter().circle_filled(r.center(), 8.0, t.warning);
                    ui.painter().text(r.center(), Align2::CENTER_CENTER, "!", theme::ui_bold(12.0), t.on_warning);
                    ui.add_space(6.0);
                    ui.label(
                        RichText::new(app.ui.language.tr("Security Warning: Macros have been disabled."))
                            .font(theme::ui_font(12.5))
                            .color(t.text),
                    );
                },
                |ui| {
                    let close_resp = icon_button(ui, Icon::Close, t.text_dim, "Dismiss", vec2(20.0, 20.0)).accessible_name("Dismiss security warning");
                    if close_resp.clicked() {
                        do_dismiss = true;
                    }
                    if ui
                        .button(RichText::new(app.ui.language.tr("View VBA…")).font(theme::ui_font(12.5)))
                        .on_hover_text("Inspect or edit this workbook's VBA modules")
                        .clicked()
                    {
                        do_view = true;
                    }
                    let enable_btn = egui::Button::new(
                        RichText::new(app.ui.language.tr("Enable Macros")).font(theme::ui_bold(12.5)).color(t.on_accent),
                    )
                    .fill(t.accent);
                    if ui.add(enable_btn).on_hover_text("Enable VBA macros for this workbook in this session").clicked() {
                        do_enable = true;
                    }
                },
            );
        });

    if do_enable {
        enable_macros(app);
        ui.ctx().request_repaint();
    } else if do_view {
        open_editor(app);
    } else if do_dismiss {
        app.vba.dismiss_trust_bar(doc_uid);
    }
}

/// Renders all open VBA modals: the VBA Module Viewer / Editor, `InputBox`, and queued `MsgBox`.
pub fn show_modals(app: &mut SheetApp, ctx: &egui::Context) {
    forget_closed_docs(app);
    editor::show(app, ctx);
    if app.message.is_some() || app.macros.question.is_some() {
        return;
    }
    if app.vba.input_box.is_some() {
        input_box_modal(app, ctx);
    } else if !app.vba.msg_queue.is_empty() {
        msg_box_modal(app, ctx);
    }
}

/// Drains unmodified non-repeat Enter and Escape presses so modal keys do not leak behind the dialog.
fn drain_modal_keys(ctx: &egui::Context) -> (bool, bool) {
    let (enter, escape) = ctx.input_mut(|i| {
        let (mut enter, mut escape) = (false, false);
        i.events.retain(|e| match e {
            egui::Event::Key { key: egui::Key::Enter, pressed: true, repeat, modifiers, .. } => {
                if !*repeat && modifiers.is_none() {
                    enter = true;
                }
                false
            }
            egui::Event::Key { key: egui::Key::Escape, pressed: true, repeat, modifiers, .. } => {
                if !*repeat && modifiers.is_none() {
                    escape = true;
                }
                false
            }
            _ => true,
        });
        (enter, escape)
    });
    (enter, escape || crate::framework::take_window_cancel(ctx))
}

fn paint_msgbox_icon(ui: &mut Ui, icon: MsgBoxIcon, t: &Tokens) {
    let (bg, fg, glyph) = match icon {
        MsgBoxIcon::Critical => (t.danger, t.on_accent, "✕"),
        MsgBoxIcon::Question => (t.accent, t.on_accent, "?"),
        MsgBoxIcon::Exclamation => (t.warning, t.on_warning, "!"),
        MsgBoxIcon::Information => (t.accent, t.on_accent, "i"),
        MsgBoxIcon::None => return,
    };
    let (r, _) = ui.allocate_exact_size(vec2(34.0, 34.0), Sense::hover());
    ui.painter().circle_filled(r.center(), 15.0, bg);
    ui.painter().text(r.center(), Align2::CENTER_CENTER, glyph, theme::ui_bold(18.0), fg);
}

fn msg_box_modal(app: &mut SheetApp, ctx: &egui::Context) {
    let Some(msg) = app.vba.msg_queue.front().cloned() else { return };
    let remaining = app.vba.msg_queue.len();
    let choices = msgbox_buttons(msg.buttons);
    let icon = msgbox_icon(msg.buttons);
    let title = if msg.title.trim().is_empty() { "GridCraft VBA".to_string() } else { msg.title.clone() };
    let (enter, escape) = drain_modal_keys(ctx);

    let mut chosen: Option<i64> = None;
    if enter && let Some(&(_, code)) = choices.first() {
        chosen = Some(code);
    } else if escape {
        chosen = choices
            .iter()
            .find(|&&(_, c)| c == VB_CANCEL)
            .or_else(|| choices.iter().find(|&&(_, c)| c == VB_NO))
            .or_else(|| choices.first())
            .map(|&(_, c)| c);
    }

    egui::Modal::new(Id::unique("gridcraft.vba_msgbox")).show(ctx, |ui| {
        let t = Tokens::get(ui.ctx());
        ui.set_width(380.0);
        ui.horizontal(|ui| {
            paint_msgbox_icon(ui, icon, &t);
            ui.vertical(|ui| {
                ui.label(RichText::new(&title).strong().color(t.text));
                ui.add_space(4.0);
                ui.add(egui::Label::new(RichText::new(&msg.prompt).color(t.text)).wrap());
            });
        });
        ui.add_space(10.0);
        ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
            for &(label, code) in choices.iter().rev() {
                if ui.add(egui::Button::new(label).min_size(vec2(72.0, 0.0))).clicked() {
                    chosen = Some(code);
                }
            }
            if remaining > 1 {
                ui.with_layout(Layout::left_to_right(Align::Center), |ui| {
                    ui.label(RichText::new(format!("1 of {remaining} messages")).font(theme::ui_font(11.5)).color(t.text_dim));
                });
            }
        });
    });

    if let Some(code) = chosen {
        app.vba.msg_queue.pop_front();
        app.vba.last_msgbox_result = Some(code);
    }
}

fn input_box_modal(app: &mut SheetApp, ctx: &egui::Context) {
    let Some(mut ib) = app.vba.input_box.take() else { return };
    let (enter, escape) = drain_modal_keys(ctx);
    let mut submit = enter;
    let mut cancel = escape;
    let title = if ib.title.trim().is_empty() { "Input".to_string() } else { ib.title.clone() };

    egui::Modal::new(Id::unique("gridcraft.vba_inputbox")).show(ctx, |ui| {
        let t = Tokens::get(ui.ctx());
        ui.set_width(380.0);
        ui.label(RichText::new(&title).strong().color(t.text));
        ui.add_space(4.0);
        let prompt_lbl = ui.add(egui::Label::new(RichText::new(&ib.prompt).color(t.text)).wrap());
        ui.add_space(6.0);
        let edit = ui
            .add(egui::TextEdit::singleline(&mut ib.value).desired_width(f32::INFINITY).id_salt("vba_inputbox_field"))
            .labelled_by(prompt_lbl.id);
        if ib.focus_requested {
            edit.request_focus();
            ib.focus_requested = false;
        }
        ui.add_space(10.0);
        ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
            if ui.add(egui::Button::new("Cancel").min_size(vec2(72.0, 0.0))).clicked() {
                cancel = true;
            }
            if ui.add(egui::Button::new("OK").min_size(vec2(72.0, 0.0))).clicked() {
                submit = true;
            }
        });
    });

    if cancel {
        return;
    }
    if submit {
        ib.collected.push(std::mem::take(&mut ib.value));
        if let Some(next_prompt) = ib.remaining_prompts.first().cloned() {
            ib.remaining_prompts.remove(0);
            ib.prompt = next_prompt;
            ib.focus_requested = true;
            app.vba.input_box = Some(ib);
        } else if app.session.active().is_some_and(|d| d.uid == ib.doc) {
            run_vba_sub(app, &ib.sub_name, ib.collected);
        }
        return;
    }
    app.vba.input_box = Some(ib);
}

#[cfg(test)]
mod tests;
