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

#[test]
fn vba_editor_immediate_output_pane_displays_debug_output_and_clears() {
    let mut h = vba_harness(
        vec![
            doc_module(
                "ThisWorkbook",
                "Public Sub Workbook_Open()\n    Debug.Print \"startup ok\"\nEnd Sub\n",
            ),
            std_module(
                "Module1",
                "Public Sub Trace()\n    Range(\"A1\").Value = 1\n    Debug.Print \"A1 = 1\"\nEnd Sub\n",
            ),
        ],
        MacroTrust::Untrusted,
    );

    // Clicking "Enable Macros" on the trust bar runs Workbook_Open and captures Debug.Print
    // even before the VBA Project Editor is opened.
    h.get_by_label("Enable Macros").click();
    h.run_steps(4);
    assert_eq!(h.state().vba.debug_output.iter().cloned().collect::<Vec<_>>(), vec!["startup ok"]);

    // Open the VBA Project Editor, verify startup output is visible, then run Trace.
    gridcraft_ui_egui::vba_ui::open_editor(h.state_mut());
    h.run_steps(4);
    assert!(h.query_by_label("Output (Immediate)").is_some());
    assert!(h.query_by_label("startup ok").is_some());

    h.get_by_label("Module1  [Standard]").click();
    h.run_steps(2);
    h.get_by_label("Run Sub").click();
    h.run_steps(4);

    assert_eq!(cell_value(&h, "A1"), Value::Number(1.0));
    assert!(h.query_by_label("A1 = 1").is_some());
    assert!(h.query_by_label_contains("Trace (").is_some());

    h.get_by_label("Clear Immediate output").click();
    h.run_steps(3);

    assert!(h.state().vba.debug_output.is_empty());
    assert!(h.state().vba.last_run_summary.is_none());
    assert!(h.query_by_label("startup ok").is_none());
    assert!(h.query_by_label("A1 = 1").is_none());
    assert!(h.query_by_label("No Debug.Print output yet.").is_some());
}

#[test]
fn vba_editor_document_modules_hide_form_preview_and_rich_userform_renders() {
    let this_wb = concat!(
        "Attribute VB_Name = \"ThisWorkbook\"\n",
        "Attribute VB_Base = \"0{00020819-0000-0000-C000-000000000046}\"\n",
        "Attribute VB_PredeclaredId = True\n",
        "Attribute VB_Exposed = True\n",
    );
    let sheet1 = concat!(
        "Attribute VB_Name = \"Sheet1\"\n",
        "Attribute VB_Base = \"0{00020820-0000-0000-C000-000000000046}\"\n",
        "Attribute VB_PredeclaredId = True\n",
        "Attribute VB_Exposed = True\n",
    );
    let form_src = concat!(
        "Begin MSForms.UserForm frmFilter\n",
        "   Caption = \"Filter Data\"\n",
        "   Begin MSForms.Frame fraCriteria\n",
        "      Caption = \"Filter Criteria\"\n",
        "      Begin MSForms.ComboBox cboTier\n",
        "         Text = \"All;Gold;Silver\"\n",
        "      End\n",
        "      Begin MSForms.ListBox lstRegion\n",
        "         Text = \"East;West\"\n",
        "      End\n",
        "   End\n",
        "   Begin MSForms.CommandButton btnRun\n",
        "      Caption = \"Run Filter\"\n",
        "   End\n",
        "End\n",
        "Attribute VB_Name = \"frmFilter\"\n",
        "Public Sub btnRun_Click()\n",
        "    Range(\"E1\").Value = \"filtered\"\n",
        "End Sub\n",
    );
    let mut h = vba_harness(
        vec![doc_module("ThisWorkbook", this_wb), doc_module("Sheet1", sheet1), doc_module("frmFilter", form_src)],
        MacroTrust::Trusted,
    );

    gridcraft_ui_egui::vba_ui::open_editor(h.state_mut());
    h.run_steps(4);

    assert!(h.query_by_label("ThisWorkbook  [Document]").is_some());
    assert!(h.query_by_label("Sheet1  [Document]").is_some());
    assert!(h.query_by_label("Form Preview").is_none(), "ThisWorkbook must not expose Form Preview");

    h.get_by_label("Sheet1  [Document]").click();
    h.run_steps(2);
    assert!(h.query_by_label("Form Preview").is_none(), "Sheet1 must not expose Form Preview");

    // Genuine UserForm exposes Form Preview and renders Frame, ComboBox, and ListBox.
    h.get_by_label("frmFilter  [Form]").click();
    h.run_steps(2);
    h.get_by_label("Form Preview").click();
    h.run_steps(3);

    assert!(h.query_by_label("Filter Data").is_some());
    assert!(h.query_by_label("Filter Criteria").is_some());
    assert!(h.query_by_label("cboTier").is_some());
    assert!(h.query_by_label("East").is_some());
    assert!(h.query_by_label("West").is_some());

    // Selecting an item in ComboBox updates form preview values.
    h.get_by_label("cboTier").click();
    h.run_steps(2);
    h.get_by_label("Gold").click();
    h.run_steps(2);
    let combo_val = h.state().vba.editor.as_ref().and_then(|ed| ed.form_values.texts.get("cboTier")).map(String::as_str);
    assert_eq!(combo_val, Some("Gold"));

    // Selecting an item in ListBox updates form preview values.
    h.get_by_label("West").click();
    h.run_steps(2);
    let picked = h.state().vba.editor.as_ref().and_then(|ed| ed.form_values.texts.get("lstRegion")).map(String::as_str);
    assert_eq!(picked, Some("West"));
}

