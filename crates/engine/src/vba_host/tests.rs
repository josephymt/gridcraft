use std::sync::Arc;

use gridcraft_calc::Calc;
use gridcraft_core::{CellError, CellRef, RangeRef, Value};
use gridcraft_model::{CalcMode, Cell, Color, Formula, MacroTrust, ModuleKind, PatternType, VbaModule, VbaProject, Workbook};
use gridcraft_vba::{VbaProgram, Vm, VmConfig, build_ovba_project_bin};
use serde_json::json;

use super::{EngineVbaHost, XL_CALCULATION_AUTOMATIC, XL_CALCULATION_MANUAL};
use crate::{DocState, Session, Trust};

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn cell_ref(a1: &str) -> Result<CellRef, Box<dyn std::error::Error>> {
    CellRef::parse(a1).ok_or_else(|| format!("invalid cell ref {a1}").into())
}

fn run_vba(wb: &mut Workbook, src: &str, sub: &str) -> Result<Vec<super::VbaMessage>, Box<dyn std::error::Error>> {
    let prog = VbaProgram::compile_source(src)?;
    let mut host = EngineVbaHost::new(wb);
    {
        let mut vm = Vm::new(&prog, &mut host, VmConfig::default())?;
        vm.call_sub(sub, &[])?;
    }
    Ok(host.take_messages())
}

fn session_with_modules(modules: Vec<VbaModule>, trust: MacroTrust) -> Session {
    let mut wb = Workbook::new();
    let proj = VbaProject::from_source_modules(modules);
    wb.vba_project = Some(Arc::new(proj));
    wb.set_macro_trust(trust);
    let mut s = Session::new();
    s.add_document(DocState::new(wb, None, "Macros.xlsm".into(), Trust::FromFile));
    s
}

fn std_module(name: &str, source: &str) -> VbaModule {
    VbaModule { name: name.into(), stream_name: name.into(), kind: ModuleKind::Standard, source: source.into() }
}

fn doc_module(name: &str, source: &str) -> VbaModule {
    VbaModule { name: name.into(), stream_name: name.into(), kind: ModuleKind::Document, source: source.into() }
}

#[test]
fn xlsm_roundtrip_extracts_vba_and_evaluates_udf_when_trusted() -> TestResult {
    let vba_src = r#"
Attribute VB_Name = "FinanceMod"
Public Function NetPrice(price As Double, taxRate As Double) As Double
    NetPrice = Round(price * (1 + taxRate), 2)
End Function
"#;
    let bin = build_ovba_project_bin(&[("FinanceMod", vba_src)])?;
    let mut wb = Workbook::new();
    wb.vba_project = Some(Arc::new(VbaProject::from_ovba_bytes(bin)?));
    let a1 = cell_ref("A1")?;
    let b1 = cell_ref("B1")?;
    let c1 = cell_ref("C1")?;
    let sh = wb.sheet_mut(0).ok_or("missing sheet")?;
    sh.set_value(a1, Value::Number(100.0));
    sh.set_value(b1, Value::Number(0.0825));
    sh.set_cell(c1, Cell::formula(Formula::new("NetPrice(A1, B1)")));

    let xlsm_bytes = gridcraft_xlsx::write_xlsx(&wb)?;
    let (mut loaded, _) = gridcraft_xlsx::read_xlsx(&xlsm_bytes)?;
    assert_eq!(loaded.macro_trust, MacroTrust::Untrusted);

    let mut calc = Calc::new();
    calc.recalc_all(&mut loaded);
    assert_eq!(loaded.sheet(0).ok_or("s")?.value(c1), Value::Error(CellError::Blocked));

    loaded.set_macro_trust(MacroTrust::Trusted);
    calc.recalc_all(&mut loaded);
    assert_eq!(loaded.sheet(0).ok_or("s")?.value(c1), Value::Number(108.25));
    Ok(())
}

#[test]
fn vba_host_range_cells_offset_resize_and_array_values() -> TestResult {
    let src = r#"
Public Sub RunTest()
    Dim arr(1 To 2, 1 To 2) As Variant
    arr(1, 1) = 10
    arr(1, 2) = 20
    arr(2, 1) = 30
    arr(2, 2) = 40
    Range("A1:B2").Value = arr

    Dim readBack As Variant
    readBack = Range("A1:B2").Value
    Cells(1, 3).Value = readBack(1, 1) + readBack(2, 2)

    Range("A1").Offset(2, 1).Value = "Moved"
    Range("D1").Resize(2, 2).Value = 7

    Dim r As Object
    Set r = Range("A1:B2")
    Cells(4, 1).Value = r.Row
    Cells(4, 2).Value = r.Column
    Cells(4, 3).Value = r.Count
    Cells(4, 4).Value = r.Address
    Cells(4, 5).Value = r.Rows.Count
    Cells(4, 6).Value = r.Columns.Count
    Cells(5, 1).Value = r.Rows(2).Address
    Cells(5, 2).Value = r.Columns(2).Address
    Cells(5, 3).Value = Range(Cells(1, 1), Cells(2, 2)).Count
End Sub
"#;
    let mut wb = Workbook::new();
    run_vba(&mut wb, src, "RunTest")?;
    let sh = wb.sheet(0).ok_or("sheet")?;
    assert_eq!(sh.value(cell_ref("A1")?), Value::Number(10.0));
    assert_eq!(sh.value(cell_ref("B2")?), Value::Number(40.0));
    assert_eq!(sh.value(cell_ref("C1")?), Value::Number(50.0));
    assert_eq!(sh.value(cell_ref("B3")?), Value::text("Moved"));
    assert_eq!(sh.value(cell_ref("D1")?), Value::Number(7.0));
    assert_eq!(sh.value(cell_ref("E2")?), Value::Number(7.0));
    assert_eq!(sh.value(cell_ref("A4")?), Value::Number(1.0));
    assert_eq!(sh.value(cell_ref("B4")?), Value::Number(1.0));
    assert_eq!(sh.value(cell_ref("C4")?), Value::Number(4.0));
    assert_eq!(sh.value(cell_ref("D4")?), Value::text("$A$1:$B$2"));
    assert_eq!(sh.value(cell_ref("E4")?), Value::Number(2.0));
    assert_eq!(sh.value(cell_ref("F4")?), Value::Number(2.0));
    assert_eq!(sh.value(cell_ref("A5")?), Value::text("$A$2:$B$2"));
    assert_eq!(sh.value(cell_ref("B5")?), Value::text("$B$1:$B$2"));
    assert_eq!(sh.value(cell_ref("C5")?), Value::Number(4.0));
    Ok(())
}

#[test]
fn vba_host_end_direction_jump_semantics() -> TestResult {
    let src = r#"
Public Sub TestEnd()
    ' Contiguous block A1:A3, gap at A4, single at A5
    Range("A1").Value = 1
    Range("A2").Value = 2
    Range("A3").Value = 3
    Range("A5").Value = 5
    ' Horizontal A1:C1, gap D1, E1
    Range("B1").Value = 10
    Range("C1").Value = 20
    Range("E1").Value = 50

    ' From A1 -> xlDown lands on A3 (end of contiguous block)
    Range("G1").Value = Range("A1").End(-4121).Row
    ' From A3 (last of block) -> xlDown jumps gap to A5
    Range("G2").Value = Range("A3").End(-4121).Row
    ' From bottom of sheet -> xlUp jumps straight to A5
    Range("G3").Value = ActiveSheet.Cells(ActiveSheet.Rows.Count, 1).End(-4162).Row
    ' From A5 -> xlUp jumps gap to A3
    Range("G4").Value = Range("A5").End(-4162).Row
    ' From A1 -> xlToRight lands on C1
    Range("G5").Value = Range("A1").End(-4161).Column
    ' From C1 -> xlToRight jumps gap to E1
    Range("G6").Value = Range("C1").End(-4161).Column
    ' From E1 -> xlToLeft jumps gap to C1
    Range("G7").Value = Range("E1").End(-4159).Column
End Sub
"#;
    let mut wb = Workbook::new();
    run_vba(&mut wb, src, "TestEnd")?;
    let sh = wb.sheet(0).ok_or("sheet")?;
    assert_eq!(sh.value(cell_ref("G1")?), Value::Number(3.0));
    assert_eq!(sh.value(cell_ref("G2")?), Value::Number(5.0));
    assert_eq!(sh.value(cell_ref("G3")?), Value::Number(5.0));
    assert_eq!(sh.value(cell_ref("G4")?), Value::Number(3.0));
    assert_eq!(sh.value(cell_ref("G5")?), Value::Number(3.0));
    assert_eq!(sh.value(cell_ref("G6")?), Value::Number(5.0));
    assert_eq!(sh.value(cell_ref("G7")?), Value::Number(3.0));
    Ok(())
}

#[test]
fn vba_host_formula_number_format_text_styles_clear_and_copy() -> TestResult {
    let src = r#"
Public Sub FormatAndCopy()
    Range("A1").Value = 0.25
    Range("A1").NumberFormat = "0.0%"
    Range("A1").Interior.Color = 255
    Range("A1").Font.Bold = True
    Range("A1").Font.Italic = True
    Range("A1").Font.Size = 14
    Range("A1").Font.Color = 16711680

    Range("B1").Formula = "=A1*4"
    Range("C1").Value = Range("A1").Text
    Range("C2").Value = Range("B1").Formula
    Range("C3").Value = Range("B1").Value
    Range("C4").Value = Range("A1").Interior.Color
    Range("C5").Value = Range("A1").Font.Size

    Range("A1:B1").Copy Range("A3")
    Range("A1").ClearContents
    Range("B1").Clear
End Sub
"#;
    let mut wb = Workbook::new();
    run_vba(&mut wb, src, "FormatAndCopy")?;
    let sh = wb.sheet(0).ok_or("sheet")?;
    // A1 had ClearContents -> value empty, style preserved!
    assert_eq!(sh.value(cell_ref("A1")?), Value::Empty);
    let a1_style = wb.styles.get(sh.style_id(cell_ref("A1")?));
    assert_eq!(a1_style.num_fmt.as_str(), "0.0%");
    assert_eq!(a1_style.fill.pattern, PatternType::Solid);
    assert_eq!(a1_style.fill.fg, Color::rgb(255, 0, 0));
    assert!(a1_style.font.bold);
    assert!(a1_style.font.italic);
    assert!((a1_style.font.size - 14.0).abs() < 0.01);
    assert_eq!(a1_style.font.color, Color::rgb(0, 0, 255));

    // B1 had Clear -> value empty, formula gone, style reset!
    assert!(sh.cell(cell_ref("B1")?).is_none());

    // Read-backs captured before Clear
    assert_eq!(sh.value(cell_ref("C1")?), Value::text("25.0%"));
    assert_eq!(sh.value(cell_ref("C2")?), Value::text("=A1*4"));
    assert_eq!(sh.value(cell_ref("C3")?), Value::Number(1.0));
    assert_eq!(sh.value(cell_ref("C4")?), Value::Number(255.0));
    assert_eq!(sh.value(cell_ref("C5")?), Value::Number(14.0));

    // Copy shifted B1's `=A1*4` to B3 as `=A3*4` and copied A1's value & style to A3
    assert_eq!(sh.value(cell_ref("A3")?), Value::Number(0.25));
    assert_eq!(wb.styles.get(sh.style_id(cell_ref("A3")?)).fill.fg, Color::rgb(255, 0, 0));
    assert_eq!(sh.cell(cell_ref("B3")?).and_then(|c| c.formula.as_ref()).map(|f| f.text.as_str()), Some("A3*4"));
    Ok(())
}

#[test]
fn vba_host_worksheets_add_rename_activate_and_used_range() -> TestResult {
    let src = r#"
Public Sub ManageSheets()
    Dim wb As Object
    Set wb = ThisWorkbook
    Range("A1").Value = wb.Name
    Range("A2").Value = wb.Worksheets.Count

    Dim ws As Object
    Set ws = wb.Worksheets.Add
    ws.Name = "Summary"
    ws.Range("B2:C3").Value = 99
    ws.Range("A1").Value = ws.Index
    ws.Range("A2").Value = ws.UsedRange.Address

    wb.Worksheets("Sheet1").Activate
    ActiveSheet.Range("A3").Value = wb.Worksheets.Count
End Sub
"#;
    let mut wb = Workbook::new();
    run_vba(&mut wb, src, "ManageSheets")?;
    assert_eq!(wb.sheets.len(), 2);
    assert_eq!(wb.active_sheet(), 0);
    let s1 = wb.sheet(0).ok_or("s1")?;
    assert_eq!(s1.value(cell_ref("A1")?), Value::text("Workbook1"));
    assert_eq!(s1.value(cell_ref("A2")?), Value::Number(1.0));
    assert_eq!(s1.value(cell_ref("A3")?), Value::Number(2.0));
    let s2 = wb.sheet(1).ok_or("s2")?;
    assert_eq!(s2.name, "Summary");
    assert_eq!(s2.value(cell_ref("A1")?), Value::Number(2.0));
    assert_eq!(s2.value(cell_ref("A2")?), Value::text("$A$1:$C$3"));
    assert_eq!(s2.value(cell_ref("B2")?), Value::Number(99.0));
    Ok(())
}

#[test]
fn vba_host_application_calculation_manual_defers_until_calculate() -> TestResult {
    let src = r#"
Public Sub CalcTest()
    Range("A1").Value = 5
    Range("B1").Formula = "=A1*10"
    Application.Calculate
    Range("C1").Value = Range("B1").Value

    Application.Calculation = -4135
    Range("A1").Value = 8
    ' Still 50 under manual calculation before Application.Calculate
    Range("C2").Value = Range("B1").Value

    Application.Calculate
    Range("C3").Value = Range("B1").Value
    Application.Calculation = -4105
End Sub
"#;
    let mut wb = Workbook::new();
    run_vba(&mut wb, src, "CalcTest")?;
    assert_eq!(wb.calc.mode, CalcMode::Automatic);
    let sh = wb.sheet(0).ok_or("sh")?;
    assert_eq!(sh.value(cell_ref("C1")?), Value::Number(50.0));
    assert_eq!(sh.value(cell_ref("C2")?), Value::Number(50.0));
    assert_eq!(sh.value(cell_ref("C3")?), Value::Number(80.0));
    assert_eq!(XL_CALCULATION_MANUAL, -4135);
    assert_eq!(XL_CALCULATION_AUTOMATIC, -4105);
    Ok(())
}

#[test]
fn vba_commands_list_trust_run_approval_undo_and_atomic_rollback() -> TestResult {
    let mod_src = r#"
Public Sub FillReport()
    Dim who As String
    who = InputBox("Enter name:", "Prompt", "DefaultUser")
    Application.ScreenUpdating = False
    Range("A1").Value = who
    Range("A2").Value = 42
    MsgBox "Done for " & who, 64, "Report"
End Sub

Public Sub FailingMacro()
    Range("A1").Value = "SHOULD_ROLL_BACK"
    Err.Raise 99, "", "intentional failure"
End Sub

Private Sub SecretHelper()
End Sub

Public Function DoubleIt(x As Double) As Double
    DoubleIt = x * 2
End Function
"#;
    let mut s = session_with_modules(vec![std_module("Mod1", mod_src)], MacroTrust::Untrusted);

    // 1. vba.list reports modules, public 0-arg subs, and public functions
    let listed = s.execute("vba.list", json!({}))?;
    assert_eq!(listed["hasProject"], json!(true));
    assert_eq!(listed["trusted"], json!(false));
    let subs = listed["subs"].as_array().ok_or("subs array")?;
    let sub_names: Vec<&str> = subs.iter().filter_map(|x| x["name"].as_str()).collect();
    assert!(sub_names.contains(&"FillReport"));
    assert!(sub_names.contains(&"FailingMacro"));
    assert!(!sub_names.contains(&"SecretHelper"));
    let funcs = listed["functions"].as_array().ok_or("funcs array")?;
    assert_eq!(funcs.len(), 1);
    assert_eq!(funcs[0]["name"], json!("DoubleIt"));
    assert_eq!(funcs[0]["minArgs"], json!(1));
    assert_eq!(funcs[0]["maxArgs"], json!(1));

    // 2. Untrusted vba.run without approve returns `approve: ...` error
    let err = s.execute("vba.run", json!({"name": "FillReport"})).err().ok_or("expected approval error")?;
    assert!(err.to_string().starts_with("approve: This workbook's VBA macros are not trusted yet."), "got: {err}");

    // 3. vba.run with approve: true enables trust and executes with InputBox & MsgBox capture
    let out = s.execute("vba.run", json!({"name": "FillReport", "inputs": ["Alice"], "approve": true}))?;
    assert_eq!(out["name"], json!("FillReport"));
    assert_eq!(out["screenUpdating"], json!(false));
    assert_eq!(out["inputPrompts"], json!(["Enter name:"]));
    assert!(out["instructions"].as_u64().unwrap_or(0) > 0);
    let msgs = out["messages"].as_array().ok_or("messages")?;
    assert_eq!(msgs.len(), 1);
    assert_eq!(msgs[0]["prompt"], json!("Done for Alice"));
    assert_eq!(msgs[0]["title"], json!("Report"));
    assert_eq!(msgs[0]["buttons"], json!(64));
    assert!(s.doc()?.wb.is_macros_trusted());
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s")?.value(cell_ref("A1")?), Value::text("Alice"));
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s")?.value(cell_ref("A2")?), Value::Number(42.0));

    // 4. Unhandled VBA runtime error rolls back atomically without mutating document or undo history
    let undo_len_before = s.doc()?.undo.len();
    let fail = s.execute("vba.run", json!({"name": "FailingMacro"}));
    assert!(fail.is_err());
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s")?.value(cell_ref("A1")?), Value::text("Alice"));
    assert_eq!(s.doc()?.undo.len(), undo_len_before);

    // 5. Single atomic edit.undo reverts the entire FillReport macro
    s.execute("edit.undo", json!({}))?;
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s")?.value(cell_ref("A1")?), Value::Empty);
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s")?.value(cell_ref("A2")?), Value::Empty);
    Ok(())
}

#[test]
fn vba_set_module_updates_ovba_recalculates_udfs_and_roundtrips_xlsm() -> TestResult {
    let mut s = Session::new();
    s.new_workbook();
    let res = s.execute(
        "vba.setModule",
        json!({
            "name": "Pricing",
            "kind": "standard",
            "source": "Public Function Triple(x As Double) As Double\n    Triple = x * 3\nEnd Function\n"
        }),
    )?;
    assert_eq!(res["name"], json!("Pricing"));
    assert_eq!(res["modules"], json!(1));

    s.execute("cell.set", json!({"cell": "A1", "input": "7"}))?;
    s.execute("cell.set", json!({"cell": "B1", "input": "=Triple(A1)"}))?;
    // Untrusted -> #BLOCKED!
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s")?.value(cell_ref("B1")?), Value::Error(CellError::Blocked));

    // Trust -> immediately recalculates to 21
    s.execute("vba.trust", json!({"trusted": true}))?;
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s")?.value(cell_ref("B1")?), Value::Number(21.0));

    // Update module -> immediately recalculates to 28
    s.execute(
        "vba.setModule",
        json!({
            "name": "Pricing",
            "source": "Public Function Triple(x As Double) As Double\n    Triple = x * 4\nEnd Function\n"
        }),
    )?;
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s")?.value(cell_ref("B1")?), Value::Number(28.0));

    // Save to .xlsm and reload -> updated module persists!
    let xlsm = gridcraft_xlsx::write_xlsx(&s.doc()?.wb)?;
    let (loaded, _) = gridcraft_xlsx::read_xlsx(&xlsm)?;
    let proj = loaded.vba_project.as_ref().ok_or("missing vba_project")?;
    assert!(proj.modules.iter().any(|m| m.name.eq_ignore_ascii_case("Pricing") && m.source.contains("x * 4")));
    Ok(())
}

#[test]
fn workbook_open_runs_on_trust_and_is_undoable() -> TestResult {
    let open_src = r#"
Private Sub Workbook_Open()
    Range("A1").Value = "Opened!"
    MsgBox "Welcome", 0, "Startup"
End Sub
"#;
    let mut s = session_with_modules(vec![doc_module("ThisWorkbook", open_src)], MacroTrust::Untrusted);
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s")?.value(cell_ref("A1")?), Value::Empty);

    let out = s.execute("vba.trust", json!({"trusted": true, "runOpen": true}))?;
    assert_eq!(out["trusted"], json!(true));
    let msgs = out["messages"].as_array().ok_or("messages")?;
    assert_eq!(msgs.len(), 1);
    assert_eq!(msgs[0]["prompt"], json!("Welcome"));
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s")?.value(cell_ref("A1")?), Value::text("Opened!"));

    // Workbook_Open ran in an undoable edit
    s.execute("edit.undo", json!({}))?;
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s")?.value(cell_ref("A1")?), Value::Empty);
    assert!(s.doc()?.wb.is_macros_trusted());
    Ok(())
}

#[test]
fn worksheet_change_fires_without_infinite_recursion_and_respects_enable_events() -> TestResult {
    let sheet_src = r#"
Private Sub Worksheet_Change(ByVal Target As Object)
    ' Writes both to B1 and back to Target without triggering infinite recursion!
    Range("B1").Value = Range("B1").Value + 1
    Range("C1").Value = Target.Address
    Target.Offset(0, 3).Value = Target.Value
End Sub
"#;
    let helper_src = r#"
Public Sub DisableEvents()
    Application.EnableEvents = False
End Sub

Public Sub EnableEventsAgain()
    Application.EnableEvents = True
End Sub
"#;
    let mut s = session_with_modules(
        vec![doc_module("Sheet1", sheet_src), std_module("Mod1", helper_src)],
        MacroTrust::Untrusted,
    );

    // Untrusted -> Worksheet_Change must NOT run
    s.execute("cell.set", json!({"cell": "A1", "input": "10"}))?;
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s")?.value(cell_ref("B1")?), Value::Empty);

    // Trust -> Worksheet_Change fires once per edit and does NOT recurse
    s.execute("vba.trust", json!({"trusted": true}))?;
    s.execute("cell.set", json!({"cell": "A1", "input": "25"}))?;
    let sh = s.doc()?.wb.sheet(0).ok_or("s")?;
    assert_eq!(sh.value(cell_ref("B1")?), Value::Number(1.0));
    assert_eq!(sh.value(cell_ref("C1")?), Value::text("$A$1"));
    assert_eq!(sh.value(cell_ref("D1")?), Value::Number(25.0));

    // Disable Application.EnableEvents -> edits no longer trigger Worksheet_Change
    s.execute("vba.run", json!({"name": "DisableEvents"}))?;
    assert!(!s.vba_enable_events());
    s.execute("cell.set", json!({"cell": "A2", "input": "99"}))?;
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s")?.value(cell_ref("B1")?), Value::Number(1.0));

    // Re-enable -> Worksheet_Change fires again
    s.execute("vba.run", json!({"name": "EnableEventsAgain"}))?;
    assert!(s.vba_enable_events());
    s.execute("cell.set", json!({"cell": "A3", "input": "50"}))?;
    let sh = s.doc()?.wb.sheet(0).ok_or("s")?;
    assert_eq!(sh.value(cell_ref("B1")?), Value::Number(2.0));
    assert_eq!(sh.value(cell_ref("C1")?), Value::text("$A$3"));
    assert_eq!(sh.value(cell_ref("D3")?), Value::Number(50.0));
    Ok(())
}

#[test]
fn vba_host_range_handle_helpers_and_colors_roundtrip() -> TestResult {
    let mut wb = Workbook::new();
    let mut host = EngineVbaHost::new(&mut wb);
    let h = host.range_handle(0, RangeRef::cell(cell_ref("B2")?))?;
    assert_ne!(h.0, 0);
    let red = super::vba_rgb_to_color(255);
    assert_eq!(red, Color::rgb(255, 0, 0));
    assert_eq!(super::color_to_vba_rgb(red, &wb.theme, [0, 0, 0]), 255);
    Ok(())
}

#[test]
fn vba_host_default_value_coercion_xl_constants_and_rgb_function() -> TestResult {
    let src = r#"
Public Sub Ergonomics()
    Range("A1") = 10
    Range("A2") = 20
    Range("A3") = Range("A1") + Range("A2")
    Cells(1, 2) = "hello"
    Range("A1").Interior.Color = RGB(255, 128, 0)
    Range("A1").Font.Color = RGB(0, 64, 255)
    Range("C1") = Range("A1").End(xlDown).Row
    Application.Calculation = xlCalculationManual
    Range("D1") = Application.Calculation
    Application.Calculation = xlCalculationAutomatic
    MsgBox "ok", vbInformation, "Ergonomics"
End Sub
"#;
    let mut wb = Workbook::new();
    let msgs = run_vba(&mut wb, src, "Ergonomics")?;
    let sh = wb.sheet(0).ok_or("sheet")?;
    assert_eq!(sh.value(cell_ref("A3")?), Value::Number(30.0));
    assert_eq!(sh.value(cell_ref("B1")?), Value::text("hello"));
    assert_eq!(sh.value(cell_ref("C1")?), Value::Number(3.0));
    assert_eq!(sh.value(cell_ref("D1")?), Value::Number(XL_CALCULATION_MANUAL as f64));
    let style = wb.styles.get(sh.style_id(cell_ref("A1")?));
    assert_eq!(style.fill.fg, Color::rgb(255, 128, 0));
    assert_eq!(style.font.color, Color::rgb(0, 64, 255));
    assert_eq!(msgs.len(), 1);
    assert_eq!(msgs[0].buttons, 64);
    Ok(())
}

#[test]
fn vba_run_budget_and_security_block_roll_back_atomically() -> TestResult {
    let src = r#"
Public Sub InfiniteLoop()
    Range("A1").Value = "PARTIAL"
    Do
        Range("A2").Value = 1
    Loop
End Sub

Public Sub TryShell()
    On Error Resume Next
    Range("A1").Value = "BEFORE_SHELL"
    Shell "echo pwned"
    Range("A2").Value = "AFTER_SHELL"
End Sub
"#;
    let mut s = session_with_modules(vec![std_module("Mod1", src)], MacroTrust::Trusted);
    let undo_before = s.doc()?.undo.len();

    let budget_err = s.execute("vba.run", json!({"name": "InfiniteLoop", "maxInstructions": 50}));
    assert!(budget_err.is_err());
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s")?.value(cell_ref("A1")?), Value::Empty);
    assert_eq!(s.doc()?.undo.len(), undo_before);

    let sec_err = s.execute("vba.run", json!({"name": "TryShell"}));
    assert!(sec_err.is_err());
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s")?.value(cell_ref("A1")?), Value::Empty);
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s")?.value(cell_ref("A2")?), Value::Empty);
    assert_eq!(s.doc()?.undo.len(), undo_before);
    Ok(())
}

#[test]
fn vba_events_multisheet_worksheet_change_trusted_open_and_userform_click() -> TestResult {
    let open_src = r#"
Private Sub Workbook_Open()
    Range("Z1").Value = "AutoOpened"
End Sub
"#;
    let s1_src = r#"
Private Sub Worksheet_Change(ByVal Target As Object)
    Range("E1").Value = "S1:" & Target.Address
End Sub
"#;
    let s2_src = r#"
Private Sub Worksheet_Change(ByVal Target As Object)
    Range("E1").Value = "S2:" & Target.Address
End Sub
"#;
    let form_src = r#"VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1
   Caption = "Demo"
   Begin MSForms.CommandButton BtnApply
      Caption = "Apply"
   End
End
Private Sub BtnApply_Click()
    Range("F1").Value = "Clicked"
End Sub
"#;
    let mut wb = Workbook::new();
    wb.sheets.push(Arc::new(gridcraft_model::Sheet::new("Sheet2")));
    wb.vba_project = Some(Arc::new(VbaProject::from_source_modules(vec![
        doc_module("ThisWorkbook", open_src),
        doc_module("Sheet1", s1_src),
        doc_module("Sheet2", s2_src),
        doc_module("UserForm1", form_src),
    ])));
    wb.set_macro_trust(MacroTrust::Trusted);

    // Opening an already-trusted workbook runs Workbook_Open automatically
    let mut s = Session::new();
    s.add_document(DocState::new(wb, None, "Trusted.xlsm".into(), Trust::Local));
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s0")?.value(cell_ref("Z1")?), Value::text("AutoOpened"));

    // vba.list identifies the UserForm module as "form"
    let listed = s.execute("vba.list", json!({}))?;
    let mods = listed["modules"].as_array().ok_or("modules")?;
    let form_mod = mods.iter().find(|m| m["name"] == "UserForm1").ok_or("UserForm1")?;
    assert_eq!(form_mod["kind"], json!("form"));

    // Qualified UserForm button click runs via vba.run
    s.execute("vba.run", json!({"name": "UserForm1.BtnApply_Click"}))?;
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s0")?.value(cell_ref("F1")?), Value::text("Clicked"));

    // Multi-sheet Worksheet_Change dispatches to the edited sheet's own module
    s.execute("range.setValues", json!({"sheet": "Sheet1", "range": "A1", "values": [[1, 2]]}))?;
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s0")?.value(cell_ref("E1")?), Value::text("S1:$A$1:$B$1"));
    assert_eq!(s.doc()?.wb.sheet(1).ok_or("s1")?.value(cell_ref("E1")?), Value::Empty);

    s.execute("cell.set", json!({"sheet": "Sheet2", "cell": "C3", "input": "7"}))?;
    assert_eq!(s.doc()?.wb.sheet(1).ok_or("s1")?.value(cell_ref("E1")?), Value::text("S2:$C$3"));

    // edit.clearContents also fires Worksheet_Change
    s.execute("edit.clearContents", json!({"sheet": "Sheet1", "range": "A1"}))?;
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s0")?.value(cell_ref("E1")?), Value::text("S1:$A$1"));
    Ok(())
}

#[test]
fn vba_trust_run_open_false_skips_workbook_open() -> TestResult {
    let open_src = r#"
Private Sub Workbook_Open()
    Range("A1").Value = "ShouldNotRun"
End Sub
"#;
    let mut s = session_with_modules(vec![doc_module("ThisWorkbook", open_src)], MacroTrust::Untrusted);
    let out = s.execute("vba.trust", json!({"trusted": true, "runOpen": false}))?;
    assert_eq!(out["trusted"], json!(true));
    assert_eq!(out["debugOutput"], json!([]));
    assert_eq!(s.doc()?.wb.sheet(0).ok_or("s")?.value(cell_ref("A1")?), Value::Empty);
    Ok(())
}

#[test]
fn vba_xlsxwriter_macro01_recorded_macro_and_app_props() -> TestResult {
    let src = r#"
Attribute VB_Name = "Module1"
Sub Macro1()
Attribute Macro1.VB_ProcData.VB_Invoke_Func = " \n14"
    Range("A1").Select
    ActiveCell.FormulaR1C1 = "123"
    Range("A1").Copy
    Application.CutCopyMode = False
    Application.DisplayAlerts = False
    Application.StatusBar = "Working..."
    Range("B1").Value = Application.CutCopyMode
    Range("B2").Value = Application.DisplayAlerts
    Range("B3").Value = Application.StatusBar
    Application.StatusBar = False
    Range("B4").Value = Application.StatusBar
End Sub
"#;
    let mut s = session_with_modules(vec![std_module("Module1", src)], MacroTrust::Trusted);
    let res = s.execute("vba.run", json!({"name": "Macro1"}))?;
    assert_eq!(res["name"], json!("Macro1"));
    let sh = s.doc()?.wb.sheet(0).ok_or("sheet")?;
    assert_eq!(sh.value(cell_ref("A1")?), Value::Number(123.0));
    assert_eq!(sh.value(cell_ref("B1")?), Value::Bool(false));
    assert_eq!(sh.value(cell_ref("B2")?), Value::Bool(false));
    assert_eq!(sh.value(cell_ref("B3")?), Value::text("Working..."));
    assert_eq!(sh.value(cell_ref("B4")?), Value::Bool(false));
    Ok(())
}

#[test]
fn vba_range_formula_r1c1_get_set_and_recalc() -> TestResult {
    let src = r#"
Public Sub TestR1C1()
    Range("A1").Value = 10
    Range("A2").Value = 20
    Range("A3").Value = 30
    Range("B1").Value = 5
    Range("B2").Value = 7

    ' Relative R1C1 formula: at C2 -> =C1+B2 (C1 is empty = 0, B2 = 7)
    Range("C1").FormulaR1C1 = "=RC[-2]+RC[-1]"
    Range("C2").FormulaR1C1 = "=R[-1]C+RC[-1]"
    Range("A4").FormulaR1C1 = "=SUM(R1C1:R3C1)"

    ' Multi-cell broadcast R1C1 writes each cell relative to itself
    Range("D1:D2").FormulaR1C1 = "=RC[-3]*2"

    ' String literal containing R1C1 must stay untouched
    Range("E1").FormulaR1C1 = "=""R1C1:"" & R1C1"

    ' Non-formula scalar coercion via FormulaR1C1
    Range("E2").FormulaR1C1 = "456"

    ' Read back scalar and 2D array FormulaR1C1
    Range("F1").Value = Range("C2").FormulaR1C1
    Range("F2").Value = Range("A4").FormulaR1C1
    Range("F3").Value = Range("E2").FormulaR1C1

    Dim arr As Variant
    arr = Range("D1:D2").FormulaR1C1
    Range("F4").Value = arr(1, 1)
    Range("F5").Value = arr(2, 1)

    ' Verify calculated values trigger recalc
    Range("G1").Value = Range("C1").Value
    Range("G2").Value = Range("C2").Value
    Range("G3").Value = Range("A4").Value
    Range("G4").Value = Range("D1").Value
    Range("G5").Value = Range("D2").Value
    Range("G6").Value = Range("E1").Value

    ' Cross-sheet R1C1 (unquoted and quoted)
    Worksheets("Data Sheet").Range("A1").Value = 99
    Range("H1").FormulaR1C1 = "='Data Sheet'!R1C1+1"
    Range("H2").Value = Range("H1").Value
End Sub
"#;
    let mut wb = Workbook::new();
    wb.sheets.push(Arc::new(gridcraft_model::Sheet::new("Data Sheet")));
    run_vba(&mut wb, src, "TestR1C1")?;
    let sh = wb.sheet(0).ok_or("sheet")?;
    assert_eq!(sh.value(cell_ref("G1")?), Value::Number(15.0));
    assert_eq!(sh.value(cell_ref("G2")?), Value::Number(22.0));
    assert_eq!(sh.value(cell_ref("G3")?), Value::Number(60.0));
    assert_eq!(sh.value(cell_ref("G4")?), Value::Number(20.0));
    assert_eq!(sh.value(cell_ref("G5")?), Value::Number(40.0));
    assert_eq!(sh.value(cell_ref("G6")?), Value::text("R1C1:10"));
    assert_eq!(sh.value(cell_ref("E2")?), Value::Number(456.0));
    assert_eq!(sh.value(cell_ref("F1")?), Value::text("=R[-1]C+RC[-1]"));
    assert_eq!(sh.value(cell_ref("F2")?), Value::text("=SUM(R1C1:R3C1)"));
    assert_eq!(sh.value(cell_ref("F3")?), Value::text("456"));
    assert_eq!(sh.value(cell_ref("F4")?), Value::text("=RC[-3]*2"));
    assert_eq!(sh.value(cell_ref("F5")?), Value::text("=RC[-3]*2"));
    assert_eq!(sh.value(cell_ref("H2")?), Value::Number(100.0));
    Ok(())
}

#[test]
fn vba_worksheet_function_and_error_1004() -> TestResult {
    let src = r#"
Public Sub TestWorksheetFunctions()
    Range("A1").Value = "Apple"
    Range("A2").Value = "Banana"
    Range("A3").Value = "Cherry"
    Range("B1").Value = 10
    Range("B2").Value = 25
    Range("B3").Value = 40
    Range("C1").Formula = "=B1*2"

    ' Application.WorksheetFunction calls + bare global WorksheetFunction
    Range("D1").Value = Application.WorksheetFunction.Sum(Range("B1:B3"))
    Range("D2").Value = WorksheetFunction.Average(Range("B1:B3"))
    Range("D3").Value = Application.WorksheetFunction.VLookup("Banana", Range("A1:B3"), 2, False)
    Range("D4").Value = Application.WorksheetFunction.CountIf(Range("B1:B3"), ">15")
    Range("D5").Value = Application.WorksheetFunction.SumIf(Range("A1:A3"), "Cherry", Range("B1:B3"))
    Range("D6").Value = Application.WorksheetFunction.Index(Range("A1:B3"), 3, 1)
    Range("D7").Value = Application.WorksheetFunction.Match("Banana", Range("A1:A3"), 0)
    Range("D8").Value = Application.WorksheetFunction.Round(12.3456, 2)
    Range("D9").Value = Application.WorksheetFunction.Sum(Range("C1"), 5)

    ' #N/A inside WorksheetFunction must raise runtime error 1004
    On Error Resume Next
    Dim missing As Variant
    missing = Application.WorksheetFunction.VLookup("NoSuchKey", Range("A1:B3"), 2, False)
    Range("E1").Value = Err.Number
    Err.Clear
    On Error GoTo 0
End Sub
"#;
    let mut wb = Workbook::new();
    run_vba(&mut wb, src, "TestWorksheetFunctions")?;
    let sh = wb.sheet(0).ok_or("sheet")?;
    assert_eq!(sh.value(cell_ref("D1")?), Value::Number(75.0));
    assert_eq!(sh.value(cell_ref("D2")?), Value::Number(25.0));
    assert_eq!(sh.value(cell_ref("D3")?), Value::Number(25.0));
    assert_eq!(sh.value(cell_ref("D4")?), Value::Number(2.0));
    assert_eq!(sh.value(cell_ref("D5")?), Value::Number(40.0));
    assert_eq!(sh.value(cell_ref("D6")?), Value::text("Cherry"));
    assert_eq!(sh.value(cell_ref("D7")?), Value::Number(2.0));
    assert_eq!(sh.value(cell_ref("D8")?), Value::Number(12.35));
    assert_eq!(sh.value(cell_ref("D9")?), Value::Number(25.0));
    assert_eq!(sh.value(cell_ref("E1")?), Value::Number(1004.0));
    Ok(())
}

#[test]
fn vba_range_find_entire_row_col_has_formula_sort_sizes_and_sheet_delete() -> TestResult {
    let src = r#"
Public Sub TestObjectModel()
    Range("A1").Value = "Item"
    Range("B1").Value = "Score"
    Range("A2").Value = "Charlie"
    Range("B2").Value = 30
    Range("A3").Value = "Alpha"
    Range("B3").Value = 10
    Range("A4").Value = "Bravo"
    Range("B4").Value = 20

    ' Range.Find hit (case-insensitive) and miss (Is Nothing)
    Dim hit As Object
    Set hit = Range("A1:B4").Find("alpha")
    If Not hit Is Nothing Then
        Range("D1").Value = hit.Address
    End If
    Dim miss As Object
    Set miss = Range("A1:B4").Find("Zulu")
    Range("D2").Value = (miss Is Nothing)

    ' Range.EntireRow and Range.EntireColumn
    Range("D3").Value = Range("B2").EntireRow.Address
    Range("D4").Value = Range("B2").EntireColumn.Address

    ' Range.HasFormula: False / True / Null (mixed)
    Range("E1").Formula = "=1+1"
    Range("E2").Formula = "=2+2"
    Range("E3").Value = 9
    Range("D5").Value = Range("E1:E2").HasFormula
    Range("D6").Value = Range("E3").HasFormula
    Range("D7").Value = IsNull(Range("E1:E3").HasFormula)

    ' Range.RowHeight and Range.ColumnWidth
    Range("A1").RowHeight = 30
    Range("A1").ColumnWidth = 20
    Range("D8").Value = Range("A1").RowHeight
    Range("D9").Value = Range("A1").ColumnWidth

    ' Range.Sort descending by Score with header
    Range("A1:B4").Sort Key1:=Range("B1"), Order1:=xlDescending, Header:=xlYes

    ' Worksheet.Delete
    Dim extra As Object
    Set extra = Worksheets.Add
    extra.Name = "TempSheet"
    Worksheets("Sheet1").Range("D10").Value = Worksheets.Count
    Worksheets("TempSheet").Delete
    Worksheets("Sheet1").Range("D11").Value = Worksheets.Count

    ' Deleting the last visible sheet must raise error 1004
    On Error Resume Next
    Worksheets("Sheet1").Delete
    Worksheets("Sheet1").Range("D12").Value = Err.Number
    Err.Clear
    On Error GoTo 0
End Sub
"#;
    let mut wb = Workbook::new();
    run_vba(&mut wb, src, "TestObjectModel")?;
    let sh = wb.sheet(0).ok_or("sheet")?;
    assert_eq!(sh.value(cell_ref("D1")?), Value::text("$A$3"));
    assert_eq!(sh.value(cell_ref("D2")?), Value::Bool(true));
    assert_eq!(sh.value(cell_ref("D3")?), Value::text("$2:$2"));
    assert_eq!(sh.value(cell_ref("D4")?), Value::text("$B:$B"));
    assert_eq!(sh.value(cell_ref("D5")?), Value::Bool(true));
    assert_eq!(sh.value(cell_ref("D6")?), Value::Bool(false));
    assert_eq!(sh.value(cell_ref("D7")?), Value::Bool(true));
    assert_eq!(sh.value(cell_ref("D8")?), Value::Number(30.0));
    assert_eq!(sh.value(cell_ref("D9")?), Value::Number(20.0));
    assert!((sh.row_height(0) - 40.0).abs() < 1e-3);
    assert!((sh.col_width(0) - 145.0).abs() < 1e-3);
    // Header row stayed at row 1, data rows sorted descending (30, 20, 10)
    assert_eq!(sh.value(cell_ref("A1")?), Value::text("Item"));
    assert_eq!(sh.value(cell_ref("A2")?), Value::text("Charlie"));
    assert_eq!(sh.value(cell_ref("B2")?), Value::Number(30.0));
    assert_eq!(sh.value(cell_ref("A3")?), Value::text("Bravo"));
    assert_eq!(sh.value(cell_ref("B3")?), Value::Number(20.0));
    assert_eq!(sh.value(cell_ref("A4")?), Value::text("Alpha"));
    assert_eq!(sh.value(cell_ref("B4")?), Value::Number(10.0));
    // Worksheet.Delete removed TempSheet cleanly and refused deleting last sheet
    assert_eq!(sh.value(cell_ref("D10")?), Value::Number(2.0));
    assert_eq!(sh.value(cell_ref("D11")?), Value::Number(1.0));
    assert_eq!(sh.value(cell_ref("D12")?), Value::Number(1004.0));
    assert_eq!(wb.sheets.len(), 1);
    Ok(())
}

#[test]
fn vba_debug_print_capture_and_document_module_kind_classification() -> TestResult {
    let this_wb_src = r#"Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Private Sub Workbook_Open()
    Debug.Print "open-log"
End Sub
"#;
    let sheet1_src = r#"Attribute VB_Name = "Sheet1"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_Creatable = False
Attribute VB_Customizable = True
"#;
    let class_src = r#"Attribute VB_Name = "MyClass"
Attribute VB_Creatable = False
Public X As Long
"#;
    let mod1_src = r#"Attribute VB_Name = "Mod1"
Public Sub EmitLogs()
    Dim n As Long
    n = 42
    Debug.Print "hello"
    Debug.Print "n="; n
End Sub
"#;
    let mut s = session_with_modules(
        vec![
            doc_module("ThisWorkbook", this_wb_src),
            doc_module("Sheet1", sheet1_src),
            doc_module("MyClass", class_src),
            std_module("Mod1", mod1_src),
        ],
        MacroTrust::Untrusted,
    );

    let listed = s.execute("vba.list", json!({}))?;
    let mods = listed["modules"].as_array().ok_or("modules")?;
    let kind_of = |name: &str| mods.iter().find(|m| m["name"] == name).and_then(|m| m["kind"].as_str()).unwrap_or("");
    assert_eq!(kind_of("ThisWorkbook"), "document");
    assert_eq!(kind_of("Sheet1"), "document");
    assert_eq!(kind_of("MyClass"), "class");
    assert_eq!(kind_of("Mod1"), "standard");

    let trusted = s.execute("vba.trust", json!({"trusted": true, "runOpen": true}))?;
    assert_eq!(trusted["debugOutput"], json!(["open-log"]));

    let ran = s.execute("vba.run", json!({"name": "EmitLogs"}))?;
    assert_eq!(ran["debugOutput"], json!(["hello", "n=42"]));
    Ok(())
}

