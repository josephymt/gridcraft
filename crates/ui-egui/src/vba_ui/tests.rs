use std::sync::Arc;

use egui::{Event, Key, Modifiers, Pos2, RawInput, Rect, vec2};
use gridcraft_engine::Session;
use gridcraft_engine::model::{MacroTrust, ModuleKind, VbaModule, VbaProject, Workbook};
use serde_json::json;

use crate::SheetApp;
use crate::dialogs::Dialog;
use crate::macro_ui::{Kind, entries, entry_label, note_result};
use crate::vba_ui::{
    MAX_DEBUG_OUTPUT_LINES, MsgBoxIcon, UserFormControlKind, VB_CANCEL, VB_NO, VB_OK, VB_YES, VbaEditorTab, VbaMsgBox, VbaSubEntry,
    enqueue_messages_from_json, forget_closed_docs, handle_vba_run_result, handle_vba_trust_result, has_form_preview, inspect_trust_prompt,
    msgbox_buttons, msgbox_icon, open_editor, parse_form_preview, parse_vba_list, parse_vba_messages, show_modals, trust_bar,
};

fn app_with_vba(modules: Vec<VbaModule>, trust: MacroTrust) -> SheetApp {
    let mut session = Session::new();
    session.new_workbook();
    let mut wb = Workbook::new();
    wb.vba_project = Some(Arc::new(VbaProject::from_source_modules(modules)));
    wb.set_macro_trust(trust);
    if let Some(doc) = session.active_mut() {
        doc.wb = Arc::new(wb);
    }
    SheetApp::new(session, Default::default())
}

fn run_frame(ctx: &egui::Context, raw: RawInput, f: impl FnMut(&mut egui::Ui)) -> egui::FullOutput {
    let mut out = ctx.run_ui(raw, f);
    out.textures_delta.clear();
    out
}

fn painted_text(out: &egui::FullOutput) -> String {
    let mut acc = String::new();
    for clipped in &out.shapes {
        collect_text(&clipped.shape, &mut acc);
    }
    acc
}

fn collect_text(shape: &egui::Shape, out: &mut String) {
    match shape {
        egui::Shape::Text(t) => {
            out.push_str(t.galley.text());
            out.push('\n');
        }
        egui::Shape::Vec(v) => {
            for s in v {
                collect_text(s, out);
            }
        }
        _ => {}
    }
}

#[test]
fn msgbox_flags_decode_buttons_and_icons() {
    assert_eq!(msgbox_buttons(0), &[("OK", VB_OK)]);
    assert_eq!(msgbox_buttons(1), &[("OK", VB_OK), ("Cancel", VB_CANCEL)]);
    assert_eq!(msgbox_buttons(4), &[("Yes", VB_YES), ("No", VB_NO)]);
    assert_eq!(msgbox_buttons(3), &[("Yes", VB_YES), ("No", VB_NO), ("Cancel", VB_CANCEL)]);
    // Combined YesNo (4) + Question (32) = 36
    assert_eq!(msgbox_buttons(36), &[("Yes", VB_YES), ("No", VB_NO)]);
    assert_eq!(msgbox_icon(36), MsgBoxIcon::Question);
    assert_eq!(msgbox_icon(16), MsgBoxIcon::Critical);
    assert_eq!(msgbox_icon(48), MsgBoxIcon::Exclamation);
    assert_eq!(msgbox_icon(64), MsgBoxIcon::Information);
    assert_eq!(msgbox_icon(0), MsgBoxIcon::None);
}

#[test]
fn parse_vba_list_and_messages_match_engine_contract() {
    let list_json = json!({
        "hasProject": true,
        "trusted": false,
        "modules": [
            {"name": "Module1", "kind": "standard", "source": "Public Sub Hi()\nEnd Sub"},
            {"name": "UserForm1", "kind": "form", "source": "Begin MSForms.UserForm UserForm1\nEnd"}
        ],
        "subs": [{"name": "Hi", "module": "Module1"}],
        "functions": [{"name": "DoubleIt", "module": "Module1", "minArgs": 1, "maxArgs": 1}]
    });
    let parsed = parse_vba_list(&list_json);
    assert!(parsed.has_project);
    assert!(!parsed.trusted);
    assert_eq!(parsed.modules.len(), 2);
    assert_eq!(parsed.modules[1].kind, "form");
    assert_eq!(parsed.subs, vec![VbaSubEntry { name: "Hi".into(), module: "Module1".into() }]);
    assert_eq!(parsed.functions.len(), 1);
    assert_eq!(parsed.functions[0].min_args, 1);

    let run_json = json!({
        "name": "Hi",
        "messages": [
            {"prompt": "Hello", "title": "Greeting", "buttons": 64},
            {"prompt": "Proceed?", "title": "Confirm", "buttons": 4}
        ]
    });
    let msgs = parse_vba_messages(&run_json);
    assert_eq!(
        msgs,
        vec![
            VbaMsgBox { title: "Greeting".into(), prompt: "Hello".into(), buttons: 64 },
            VbaMsgBox { title: "Confirm".into(), prompt: "Proceed?".into(), buttons: 4 },
        ]
    );
}

#[test]
fn handle_vba_run_result_queues_msgboxes_or_opens_inputbox() {
    let mut app = app_with_vba(Vec::new(), MacroTrust::Trusted);

    // 1. Missing inputs -> opens InputBox instead of immediately showing stale messages.
    handle_vba_run_result(
        &mut app,
        &json!({"name": "AskUser"}),
        &json!({
            "name": "AskUser",
            "messages": [{"prompt": "Hello ", "title": "", "buttons": 0}],
            "inputPrompts": ["First name?", "Last name?"],
            "instructions": 12,
            "screenUpdating": true
        }),
    );
    let ib = app.vba.input_box.as_ref().expect("InputBox opened");
    assert_eq!(ib.sub_name, "AskUser");
    assert_eq!(ib.prompt, "First name?");
    assert_eq!(ib.remaining_prompts, vec!["Last name?".to_string()]);
    assert!(app.vba.msg_queue.is_empty());

    // 2. All inputs supplied -> enqueues MsgBox messages and does not reopen InputBox.
    app.vba.input_box = None;
    handle_vba_run_result(
        &mut app,
        &json!({"name": "AskUser", "inputs": ["Ada", "Lovelace"]}),
        &json!({
            "name": "AskUser",
            "messages": [{"prompt": "Hello Ada Lovelace", "title": "Done", "buttons": 64}],
            "inputPrompts": ["First name?", "Last name?"],
            "instructions": 15,
            "screenUpdating": true
        }),
    );
    assert!(app.vba.input_box.is_none());
    assert_eq!(app.vba.msg_queue.len(), 1);
    assert_eq!(app.vba.msg_queue[0].prompt, "Hello Ada Lovelace");
}

#[test]
fn userform_parser_extracts_controls_and_ignores_plain_modules() {
    assert!(parse_form_preview("Module1", "Public Sub Main()\nEnd Sub").is_none());
    assert!(!has_form_preview("standard", "Public Sub Main()\nEnd Sub"));

    let frm = r#"
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmOrder
   Caption         =   "Order ""Entry""" ' form title
   ClientHeight    =   240
   ClientWidth     =   360
   Begin MSForms.Label lblTitle
      Caption = "Customer Name:"
   End
   Begin MSForms.TextBox txtCustomer
      Text = "Acme"
   End
   Begin MSForms.CheckBox chkRush
      Caption = "Rush delivery"
      Value = -1
   End
   Begin MSForms.CommandButton btnSubmit
      Caption = "Submit Order"
   End
End
Attribute VB_Name = "frmOrder"
"#;
    assert!(has_form_preview("form", frm));
    let spec = parse_form_preview("UserForm1", frm).expect("parsed userform");
    assert_eq!(spec.name, "frmOrder");
    assert_eq!(spec.caption, "Order \"Entry\"");
    assert_eq!(spec.controls.len(), 4);
    assert_eq!(spec.controls[0].kind, UserFormControlKind::Label);
    assert_eq!(spec.controls[0].caption, "Customer Name:");
    assert_eq!(spec.controls[1].kind, UserFormControlKind::TextBox);
    assert_eq!(spec.controls[1].text, "Acme");
    assert_eq!(spec.controls[2].kind, UserFormControlKind::CheckBox);
    assert_eq!(spec.controls[2].caption, "Rush delivery");
    assert!(spec.controls[2].checked);
    assert_eq!(spec.controls[3].kind, UserFormControlKind::CommandButton);
    assert_eq!(spec.controls[3].caption, "Submit Order");
}

#[test]
fn trust_bar_renders_for_untrusted_vba_and_respects_dismiss_and_trust() {
    let module = VbaModule {
        name: "Module1".into(),
        stream_name: "Module1".into(),
        kind: ModuleKind::Standard,
        source: "Public Sub Main()\nEnd Sub".into(),
    };
    let mut app = app_with_vba(vec![module], MacroTrust::Untrusted);
    let uid = app.session.active().expect("doc").uid;
    assert!(inspect_trust_prompt(&app).is_some_and(|p| p.has_vba && p.trust == MacroTrust::Untrusted));

    let ctx = egui::Context::default();
    crate::framework::install_headless(&ctx);
    ctx.set_fonts(crate::theme::font_definitions());
    let raw = RawInput { screen_rect: Some(Rect::from_min_size(Pos2::ZERO, vec2(1000.0, 600.0))), ..Default::default() };

    let out = run_frame(&ctx, raw.clone(), |ui| trust_bar(&mut app, ui));
    let text = painted_text(&out);
    assert!(text.contains("Security Warning: Macros have been disabled."), "{text}");
    assert!(text.contains("Enable Macros"), "{text}");
    assert!(text.contains("View VBA…"), "{text}");

    // Dismissing hides the bar for this workbook only.
    app.vba.dismiss_trust_bar(uid);
    let out = run_frame(&ctx, raw.clone(), |ui| trust_bar(&mut app, ui));
    assert!(!painted_text(&out).contains("Security Warning"), "dismissed bar stays hidden");

    // Closing the workbook prunes dismissed uids.
    app.session.new_workbook();
    let other_uid = app.session.active().expect("second doc").uid;
    assert!(!app.vba.is_trust_bar_dismissed(other_uid));
    forget_closed_docs(&mut app);
    assert!(app.vba.is_trust_bar_dismissed(uid), "still open workbook remains dismissed");
}

#[test]
fn msgbox_modal_pops_queue_on_enter_and_escape() {
    let mut app = app_with_vba(Vec::new(), MacroTrust::Trusted);
    let added = enqueue_messages_from_json(
        &mut app,
        &json!({
            "messages": [
                {"prompt": "First message", "title": "Step 1", "buttons": 4},
                {"prompt": "Second message", "title": "Step 2", "buttons": 0}
            ]
        }),
    );
    assert_eq!(added, 2);
    assert!(app.vba.has_modal());

    let ctx = egui::Context::default();
    crate::framework::install_headless(&ctx);
    ctx.set_fonts(crate::theme::font_definitions());
    let base_raw = RawInput { screen_rect: Some(Rect::from_min_size(Pos2::ZERO, vec2(800.0, 600.0))), ..Default::default() };

    let _ = run_frame(&ctx, base_raw.clone(), |ui| show_modals(&mut app, ui.ctx()));
    let out = run_frame(&ctx, base_raw.clone(), |ui| show_modals(&mut app, ui.ctx()));
    let text = painted_text(&out);
    assert!(text.contains("First message"), "{text}");
    assert!(text.contains("Yes") && text.contains("No"), "{text}");
    assert!(text.contains("1 of 2 messages"), "{text}");

    // Escape on Yes/No dismisses with VB_NO and advances to second message.
    let mut esc_raw = base_raw.clone();
    esc_raw.events.push(Event::Key { key: Key::Escape, physical_key: None, pressed: true, repeat: false, modifiers: Modifiers::NONE });
    let _ = run_frame(&ctx, esc_raw, |ui| show_modals(&mut app, ui.ctx()));
    assert_eq!(app.vba.last_msgbox_result, Some(VB_NO));
    assert_eq!(app.vba.msg_queue.len(), 1);

    // Enter on OK dismisses with VB_OK and empties the queue.
    let mut enter_raw = base_raw;
    enter_raw.events.push(Event::Key { key: Key::Enter, physical_key: None, pressed: true, repeat: false, modifiers: Modifiers::NONE });
    let _ = run_frame(&ctx, enter_raw, |ui| show_modals(&mut app, ui.ctx()));
    assert_eq!(app.vba.last_msgbox_result, Some(VB_OK));
    assert!(app.vba.msg_queue.is_empty());
    assert!(!app.vba.has_modal());
}

#[test]
fn editor_renders_modules_code_and_userform_preview() {
    let frm = "Begin MSForms.UserForm frmHello\nCaption = \"Hello Form\"\nBegin MSForms.Label lblMsg\nCaption = \"Welcome\"\nEnd\nBegin MSForms.CommandButton btnGo\nCaption = \"Go\"\nEnd\nEnd\nPublic Sub btnGo_Click()\nEnd Sub\n";
    let mut app = app_with_vba(
        vec![
            VbaModule {
                name: "Module1".into(),
                stream_name: "Module1".into(),
                kind: ModuleKind::Standard,
                source: "Public Sub Demo()\nEnd Sub".into(),
            },
            VbaModule { name: "frmHello".into(), stream_name: "frmHello".into(), kind: ModuleKind::Document, source: frm.into() },
        ],
        MacroTrust::Untrusted,
    );
    open_editor(&mut app);
    let ed = app.vba.editor.as_mut().expect("editor opened");
    assert_eq!(ed.modules.len(), 2);
    assert_eq!(ed.selected_module.as_deref(), Some("Module1"));
    // Switch to form module and Form Preview tab.
    ed.selected_module = Some("frmHello".into());
    ed.draft_source = frm.into();
    ed.tab = VbaEditorTab::FormPreview;

    let ctx = egui::Context::default();
    crate::framework::install_headless(&ctx);
    ctx.set_fonts(crate::theme::font_definitions());
    let raw = RawInput { screen_rect: Some(Rect::from_min_size(Pos2::ZERO, vec2(1000.0, 700.0))), ..Default::default() };
    let _ = run_frame(&ctx, raw.clone(), |ui| show_modals(&mut app, ui.ctx()));
    let out = run_frame(&ctx, raw, |ui| show_modals(&mut app, ui.ctx()));
    let text = painted_text(&out);
    assert!(text.contains("VBA Project Editor"), "{text}");
    assert!(text.contains("Module1  [Standard]"), "{text}");
    assert!(text.contains("frmHello  [Form]"), "{text}");
    assert!(text.contains("Hello Form"), "{text}");
    assert!(text.contains("Welcome"), "{text}");
    assert!(text.contains("Go"), "{text}");
}

#[test]
fn macro_dialog_entries_include_vba_subs_from_vba_list() {
    let app = app_with_vba(Vec::new(), MacroTrust::Untrusted);
    let mut d = Dialog::custom("macros", "Macros", json!({}));
    d.values.insert(
        "vbaList".into(),
        json!({
            "hasProject": true,
            "trusted": false,
            "modules": [{"name": "Sales", "kind": "standard", "source": ""}],
            "subs": [{"name": "RefreshTotals", "module": "Sales"}],
            "functions": []
        }),
    );
    let (list, has_vba) = entries(&app, &d);
    assert!(has_vba);
    assert_eq!(list.len(), 1);
    assert_eq!(list[0].kind, Kind::Vba);
    assert_eq!(entry_label(&list[0]), "RefreshTotals    (VBA · Sales)");
}

#[test]
fn debug_output_captures_run_and_trust_results_and_caps_buffer() {
    let mut app = app_with_vba(Vec::new(), MacroTrust::Trusted);

    // Capture via macro_ui::note_result for both vba.run (e.g. Alt+F8) and vba.trust (trust bar).
    note_result(
        &mut app,
        "vba.trust",
        &json!({"trusted": true}),
        &json!({
            "trusted": true,
            "messages": [],
            "debugOutput": ["boot-1", "boot-2"],
            "instructions": 9
        }),
    );
    assert_eq!(app.vba.debug_output.iter().cloned().collect::<Vec<_>>(), vec!["boot-1", "boot-2"]);
    assert_eq!(app.vba.last_run_summary.as_deref(), Some("Workbook_Open (9 instructions)"));

    note_result(
        &mut app,
        "vba.run",
        &json!({"name": "CalcTotals"}),
        &json!({
            "name": "CalcTotals",
            "messages": [],
            "inputPrompts": [],
            "debugOutput": ["sum=42"],
            "instructions": 1
        }),
    );
    assert_eq!(app.vba.debug_output.iter().cloned().collect::<Vec<_>>(), vec!["boot-1", "boot-2", "sum=42"]);
    assert_eq!(app.vba.last_run_summary.as_deref(), Some("CalcTotals (1 instruction)"));

    // Bounded buffer retains only the newest MAX_DEBUG_OUTPUT_LINES lines.
    let total = MAX_DEBUG_OUTPUT_LINES + 50;
    let overflow: Vec<String> = (0..total).map(|i| format!("line-{i}")).collect();
    let _ = handle_vba_trust_result(&mut app, &json!({"debugOutput": overflow, "instructions": 100}));
    assert_eq!(app.vba.debug_output.len(), MAX_DEBUG_OUTPUT_LINES);
    assert_eq!(app.vba.debug_output.front().map(String::as_str), Some("line-50"));
    assert_eq!(app.vba.debug_output.back().map(String::as_str), Some(format!("line-{}", total - 1).as_str()));

    app.vba.clear_debug_output();
    assert!(app.vba.debug_output.is_empty());
    assert!(app.vba.last_run_summary.is_none());
}

#[test]
fn editor_immediate_output_pane_renders_debug_lines_and_clears() {
    let mut app = app_with_vba(
        vec![VbaModule {
            name: "Module1".into(),
            stream_name: "Module1".into(),
            kind: ModuleKind::Standard,
            source: "Public Sub Trace()\n    Debug.Print \"hi\"\nEnd Sub".into(),
        }],
        MacroTrust::Trusted,
    );
    handle_vba_run_result(
        &mut app,
        &json!({"name": "Trace"}),
        &json!({
            "name": "Trace",
            "messages": [],
            "inputPrompts": [],
            "debugOutput": ["step 1", "total = 42"],
            "instructions": 18
        }),
    );
    open_editor(&mut app);

    let ctx = egui::Context::default();
    crate::framework::install_headless(&ctx);
    ctx.set_fonts(crate::theme::font_definitions());
    let raw = RawInput { screen_rect: Some(Rect::from_min_size(Pos2::ZERO, vec2(1000.0, 700.0))), ..Default::default() };
    let _ = run_frame(&ctx, raw.clone(), |ui| show_modals(&mut app, ui.ctx()));
    let out = run_frame(&ctx, raw.clone(), |ui| show_modals(&mut app, ui.ctx()));
    let text = painted_text(&out);
    assert!(text.contains("Output (Immediate)"), "{text}");
    assert!(text.contains("Trace (18 instructions)"), "{text}");
    assert!(text.contains("step 1"), "{text}");
    assert!(text.contains("total = 42"), "{text}");
    assert!(text.contains("Clear"), "{text}");

    app.vba.clear_debug_output();
    let out = run_frame(&ctx, raw, |ui| show_modals(&mut app, ui.ctx()));
    let text = painted_text(&out);
    assert!(text.contains("No Debug.Print output yet."), "{text}");
    assert!(!text.contains("step 1"), "{text}");
}

#[test]
fn document_modules_show_document_badge_without_form_preview_tab() {
    let this_wb = concat!(
        "Attribute VB_Name = \"ThisWorkbook\"\n",
        "Attribute VB_Base = \"0{00020819-0000-0000-C000-000000000046}\"\n",
        "Attribute VB_PredeclaredId = True\n",
        "Attribute VB_Exposed = True\n",
        "Private Sub Workbook_Open()\nEnd Sub\n",
    );
    let sheet1 = concat!(
        "Attribute VB_Name = \"Sheet1\"\n",
        "Attribute VB_Base = \"0{00020820-0000-0000-C000-000000000046}\"\n",
        "Attribute VB_PredeclaredId = True\n",
        "Attribute VB_Exposed = True\n",
    );
    assert!(parse_form_preview("ThisWorkbook", this_wb).is_none());
    assert!(parse_form_preview("Sheet1", sheet1).is_none());
    assert!(!has_form_preview("document", this_wb));
    assert!(!has_form_preview("document", sheet1));

    let mut app = app_with_vba(
        vec![
            VbaModule { name: "ThisWorkbook".into(), stream_name: "ThisWorkbook".into(), kind: ModuleKind::Document, source: this_wb.into() },
            VbaModule { name: "Sheet1".into(), stream_name: "Sheet1".into(), kind: ModuleKind::Document, source: sheet1.into() },
        ],
        MacroTrust::Trusted,
    );
    open_editor(&mut app);

    let ctx = egui::Context::default();
    crate::framework::install_headless(&ctx);
    ctx.set_fonts(crate::theme::font_definitions());
    let raw = RawInput { screen_rect: Some(Rect::from_min_size(Pos2::ZERO, vec2(1000.0, 700.0))), ..Default::default() };
    let _ = run_frame(&ctx, raw.clone(), |ui| show_modals(&mut app, ui.ctx()));
    let out = run_frame(&ctx, raw, |ui| show_modals(&mut app, ui.ctx()));
    let text = painted_text(&out);
    assert!(text.contains("ThisWorkbook  [Document]"), "{text}");
    assert!(text.contains("Sheet1  [Document]"), "{text}");
    assert!(!text.contains("Form Preview"), "Document module must not show Form Preview tab: {text}");
}

#[test]
fn userform_preview_renders_combobox_listbox_and_frame_controls() {
    let frm = concat!(
        "Begin MSForms.UserForm frmShipping\n",
        "   Caption = \"Shipping Setup\"\n",
        "   Begin MSForms.Frame fraOptions\n",
        "      Caption = \"Delivery Options\"\n",
        "      Begin MSForms.ComboBox cboSpeed\n",
        "         Text = \"Standard;Express;Overnight\"\n",
        "      End\n",
        "      Begin MSForms.ListBox lstRegions\n",
        "         Text = \"North;South;West\"\n",
        "      End\n",
        "   End\n",
        "   Begin MSForms.CommandButton btnSave\n",
        "      Caption = \"Save\"\n",
        "   End\n",
        "End\n",
        "Public Sub btnSave_Click()\nEnd Sub\n",
    );
    let spec = parse_form_preview("frmShipping", frm).expect("parsed shipping form");
    assert_eq!(spec.controls.len(), 4);
    assert_eq!(spec.controls[0].kind, UserFormControlKind::Frame);
    assert_eq!(spec.controls[1].kind, UserFormControlKind::ComboBox);
    assert_eq!(spec.controls[2].kind, UserFormControlKind::ListBox);
    assert_eq!(spec.controls[3].kind, UserFormControlKind::CommandButton);

    let mut app = app_with_vba(
        vec![VbaModule { name: "frmShipping".into(), stream_name: "frmShipping".into(), kind: ModuleKind::Document, source: frm.into() }],
        MacroTrust::Trusted,
    );
    open_editor(&mut app);
    if let Some(ed) = app.vba.editor.as_mut() {
        ed.tab = VbaEditorTab::FormPreview;
    }

    let ctx = egui::Context::default();
    crate::framework::install_headless(&ctx);
    ctx.set_fonts(crate::theme::font_definitions());
    let raw = RawInput { screen_rect: Some(Rect::from_min_size(Pos2::ZERO, vec2(1000.0, 700.0))), ..Default::default() };
    let _ = run_frame(&ctx, raw.clone(), |ui| show_modals(&mut app, ui.ctx()));
    let out = run_frame(&ctx, raw, |ui| show_modals(&mut app, ui.ctx()));
    let text = painted_text(&out);
    assert!(text.contains("Shipping Setup"), "{text}");
    assert!(text.contains("Delivery Options"), "{text}");
    assert!(text.contains("Standard"), "{text}");
    assert!(text.contains("North"), "{text}");
    assert!(text.contains("South"), "{text}");
    assert!(text.contains("West"), "{text}");
    assert!(text.contains("Save"), "{text}");
}

