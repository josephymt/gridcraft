//! End-to-end kittest UI tests for VBA support: Enable Macros security bar, clickable status bar
//! badge, Alt+F8 Macros dialog integration with approval + MsgBox queue, InputBox prompt flow,
//! VBA Module Viewer/Editor (`vba.setModule`), and interactive UserForm preview.

use std::sync::Arc;

use egui_kittest::kittest::Queryable as _;
use gridcraft_engine::Session;
use gridcraft_engine::core::{CellRef, Value};
use gridcraft_engine::model::{MacroTrust, ModuleKind, VbaModule, VbaProject, Workbook};
use gridcraft_ui_egui::vba_ui::VB_YES;
use serde_json::json;

use crate::common::{Harness, app, builder, harness_with};

fn vba_harness(modules: Vec<VbaModule>, trust: MacroTrust) -> Harness {
    let mut session = Session::new();
    session.new_workbook();
    let mut wb = Workbook::new();
    wb.vba_project = Some(Arc::new(VbaProject::from_source_modules(modules)));
    wb.set_macro_trust(trust);
    session.active_mut().expect("active doc").wb = Arc::new(wb);
    harness_with(builder().with_size(egui::vec2(1280.0, 800.0)), app(session), 4)
}

fn cell_value(h: &Harness, a1: &str) -> Value {
    h.state()
        .session
        .active()
        .and_then(|d| d.wb.active().map(|s| s.value(CellRef::parse(a1).unwrap_or_default())))
        .unwrap_or_default()
}

fn std_module(name: &str, source: &str) -> VbaModule {
    VbaModule { name: name.into(), stream_name: name.into(), kind: ModuleKind::Standard, source: source.into() }
}

fn doc_module(name: &str, source: &str) -> VbaModule {
    VbaModule { name: name.into(), stream_name: name.into(), kind: ModuleKind::Document, source: source.into() }
}

#[test]
fn vba_trust_bar_enables_macros_runs_workbook_open_and_updates_status_bar() {
    let mut h = vba_harness(
        vec![
            doc_module(
                "ThisWorkbook",
                "Public Sub Workbook_Open()\n    Range(\"A1\").Value = \"opened\"\n    MsgBox \"Welcome!\", 64, \"Startup\"\nEnd Sub\n",
            ),
            std_module("Module1", "Public Sub Ping()\n    Range(\"A2\").Value = 7\nEnd Sub\n"),
        ],
        MacroTrust::Untrusted,
    );

    // Status bar keeps the exact untrusted label, and the top security bar appears.
    assert!(h.query_by_label("Macros preserved (not executed)").is_some());
    assert!(h.query_by_label("Security Warning: Macros have been disabled.").is_some());

    // Clicking "Enable Macros" runs `vba.trust`, updates status bar, hides the security bar,
    // executes Workbook_Open, and surfaces its MsgBox.
    h.get_by_label("Enable Macros").click();
    h.run_steps(4);

    assert!(h.state().session.active().expect("doc").wb.is_macros_trusted());
    assert!(h.query_by_label("Security Warning: Macros have been disabled.").is_none());
    assert!(h.query_by_label("VBA macros enabled").is_some());
    assert_eq!(cell_value(&h, "A1"), Value::Text("opened".into()));
    assert!(h.query_by_label("Welcome!").is_some(), "Workbook_Open MsgBox is displayed");

    h.get_by_label("OK").click();
    h.run_steps(2);
    assert!(h.state().vba.msg_queue.is_empty());
}

#[test]
fn vba_trust_bar_dismiss_is_per_workbook_and_badge_opens_editor() {
    let mut h = vba_harness(vec![std_module("Module1", "Public Sub Demo()\nEnd Sub\n")], MacroTrust::Untrusted);
    let doc1 = h.state().session.active().expect("doc1").uid;
    assert!(h.query_by_label("Security Warning: Macros have been disabled.").is_some());

    // Dismiss the bar for workbook 1.
    h.get_by_label("Dismiss security warning").click();
    h.run_steps(2);
    assert!(h.state().vba.is_trust_bar_dismissed(doc1));
    assert!(h.query_by_label("Security Warning: Macros have been disabled.").is_none());

    // Status bar badge stays visible and clicking it opens the VBA Project Editor.
    h.get_by_label("Macros preserved (not executed)").click();
    h.run_steps(3);
    assert!(h.state().vba.editor.is_some());
    assert!(h.query_by_label("VBA Project Editor").is_some());
}

#[test]
fn vba_alt_f8_macros_dialog_lists_approves_and_runs_vba_subs_with_msgbox() {
    let mut h = vba_harness(
        vec![std_module(
            "Sales",
            "Public Sub StampTotal()\n    Range(\"B2\").Value = \"stamped\"\n    MsgBox \"Continue?\", 4, \"Confirm\"\nEnd Sub\n",
        )],
        MacroTrust::Untrusted,
    );

    h.state_mut().open_dialog("macros", json!({}));
    h.run_steps(3);

    assert!(h.query_by_label("StampTotal    (VBA · Sales)").is_some(), "VBA Sub is listed in Alt+F8");
    assert!(h.query_by_label("View / Edit VBA…").is_some());

    // Select the VBA Sub and click Run while untrusted -> approval question modal opens.
    h.get_by_label("StampTotal    (VBA · Sales)").click();
    h.run_steps(2);
    h.get_by_label("Run").click();
    h.run_steps(3);
    assert!(h.state().macros.question.is_some(), "untrusted vba.run prompts for approval");

    // Approve running -> executes the Sub, writes B2, and queues the Yes/No MsgBox.
    h.get_by_label("Run").click();
    h.run_steps(3);
    assert!(h.state().macros.question.is_none());
    assert_eq!(cell_value(&h, "B2"), Value::Text("stamped".into()));
    assert!(h.query_by_label("Continue?").is_some());

    h.get_by_label("Yes").click();
    h.run_steps(2);
    assert_eq!(h.state().vba.last_msgbox_result, Some(VB_YES));
    assert!(h.state().vba.msg_queue.is_empty());
}

#[test]
fn vba_editor_saves_module_and_userform_button_runs_click_handler() {
    let form_src = concat!(
        "Begin MSForms.UserForm frmCalc\n",
        "   Caption = \"Calculator Form\"\n",
        "   Begin MSForms.Label lblNote\n",
        "      Caption = \"Click Apply to write C3\"\n",
        "   End\n",
        "   Begin MSForms.TextBox txtNote\n",
        "      Text = \"hello\"\n",
        "   End\n",
        "   Begin MSForms.CheckBox chkReady\n",
        "      Caption = \"Ready\"\n",
        "      Value = -1\n",
        "   End\n",
        "   Begin MSForms.CommandButton btnApply\n",
        "      Caption = \"Apply\"\n",
        "   End\n",
        "End\n",
        "Attribute VB_Name = \"frmCalc\"\n",
        "Public Sub btnApply_Click()\n",
        "    Range(\"C3\").Value = 99\n",
        "End Sub\n",
    );
    let mut h = vba_harness(
        vec![std_module("Module1", "Public Sub FillA1()\n    Range(\"A1\").Value = 10\nEnd Sub\n"), doc_module("frmCalc", form_src)],
        MacroTrust::Trusted,
    );

    gridcraft_ui_egui::vba_ui::open_editor(h.state_mut());
    h.run_steps(3);

    // Edit Module1 source, save via `vba.setModule`, and run it.
    {
        let ed = h.state_mut().vba.editor.as_mut().expect("editor open");
        ed.draft_source = "Public Sub FillA1()\n    Range(\"A1\").Value = 42\nEnd Sub\n".into();
        ed.dirty = true;
    }
    h.run_steps(2);
    h.get_by_label("Save Module *").click();
    h.run_steps(3);
    assert!(!h.state().vba.editor.as_ref().expect("editor").dirty);

    h.get_by_label("Run Sub").click();
    h.run_steps(3);
    assert_eq!(cell_value(&h, "A1"), Value::Number(42.0));

    // Switch to the UserForm module, open Form Preview, and click the CommandButton.
    h.get_by_label("frmCalc  [Form]").click();
    h.run_steps(2);
    h.get_by_label("Form Preview").click();
    h.run_steps(2);
    assert!(h.query_by_label("Calculator Form").is_some());
    assert!(h.query_by_label("Click Apply to write C3").is_some());

    h.get_by_label("Apply").click();
    h.run_steps(3);
    assert_eq!(cell_value(&h, "C3"), Value::Number(99.0));
}

#[test]
fn vba_inputbox_modal_collects_user_input_and_reruns_sub() {
    let mut h = vba_harness(
        vec![std_module(
            "Module1",
            "Public Sub AskName()\n    Dim who As String\n    who = InputBox(\"Enter your name:\")\n    Range(\"D1\").Value = \"Hi \" & who\nEnd Sub\n",
        )],
        MacroTrust::Trusted,
    );

    gridcraft_ui_egui::vba_ui::run_vba_sub(h.state_mut(), "AskName", Vec::new());
    h.run_steps(3);

    assert!(h.state().vba.input_box.is_some(), "InputBox modal opened for missing input");
    assert!(h.query_by_label("Enter your name:").is_some());

    if let Some(ib) = h.state_mut().vba.input_box.as_mut() {
        ib.value = "Grace".into();
    }
    h.run_steps(2);
    h.get_by_label("OK").click();
    h.run_steps(3);

    assert!(h.state().vba.input_box.is_none());
    assert_eq!(cell_value(&h, "D1"), Value::Text("Hi Grace".into()));
}
