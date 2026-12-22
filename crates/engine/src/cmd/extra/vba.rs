//! Engine commands (`vba.trust`, `vba.list`, `vba.run`, `vba.setModule`) and workbook/worksheet
//! VBA event hooks (`Workbook_Open`, `Worksheet_Change`).

use std::sync::Arc;

use gridcraft_core::RangeRef;
use gridcraft_model::{MacroTrust, ModuleKind, VbaProject};
use gridcraft_vba::{Variant, VbaError, VbaProgram, Vm, VmConfig};
use serde_json::{Value as Json, json};

use super::{CommandSpec, EngineError, Result, Session, bad, cmd, edit, has_doc, str_param};
use crate::Selection;
use crate::vba_host::{EngineVbaHost, VbaMessage};

/// Maximum VBA module source size accepted by `vba.setModule` (16 MiB).
const MAX_MODULE_SOURCE_BYTES: usize = 16 * 1024 * 1024;

pub(super) fn specs() -> Vec<CommandSpec> {
    vec![
        cmd!(
            noundo "vba.trust",
            "Trust VBA Macros",
            ["Automate", "Scripting Tools"],
            None,
            "{trusted?: bool (default true), runOpen?: bool (default true)} → {trusted, messages: [{prompt, title, buttons}], debugOutput: [String]}",
            has_doc,
            trust
        ),
        cmd!(
            query "vba.list",
            "List VBA Project",
            [],
            None,
            "{} → {hasProject, trusted, modules: [{name, kind, source}], subs: [{name, module}], functions: [{name, module, minArgs, maxArgs}]}",
            has_doc,
            list
        ),
        cmd!(
            "vba.run",
            "Run VBA Macro",
            [],
            None,
            "{name, inputs?: [String], maxInstructions?: u64, approve?: bool} → {name, messages: [{prompt, title, buttons}], inputPrompts: [String], debugOutput: [String], instructions, screenUpdating}",
            has_doc,
            run
        ),
        cmd!(
            "vba.setModule",
            "Update VBA Module",
            [],
            None,
            "{name, source, kind?: standard|class|document|form} → {name, modules}",
            has_doc,
            set_module
        ),
    ]
}

fn module_kind_str(kind: ModuleKind, source: &str) -> &'static str {
    match kind {
        ModuleKind::Standard => "standard",
        ModuleKind::Document => {
            if gridcraft_vba::parse_userform_spec(source).is_some() {
                "form"
            } else if source.contains("00020819-")
                || source.contains("00020820-")
                || source.contains("Attribute VB_Customizable = True")
            {
                "document"
            } else if source.contains("Attribute VB_Creatable") {
                "class"
            } else {
                "document"
            }
        }
    }
}

fn parse_module_kind(raw: &str) -> Option<ModuleKind> {
    match raw.trim().to_ascii_lowercase().as_str() {
        "standard" => Some(ModuleKind::Standard),
        "class" | "document" | "form" => Some(ModuleKind::Document),
        _ => None,
    }
}

fn parse_optional_bool(cmd_id: &str, p: &Json, key: &str, default: bool) -> Result<bool> {
    match p.get(key) {
        None | Some(Json::Null) => Ok(default),
        Some(Json::Bool(b)) => Ok(*b),
        Some(_) => Err(bad(cmd_id, format!("`{key}` must be true or false"))),
    }
}

fn compile_lenient(project: &VbaProject) -> VbaProgram {
    match VbaProgram::compile_project(project) {
        Ok(prog) => prog,
        Err(_) => {
            let valid = project.modules.iter().filter(|m| gridcraft_vba::parse_module(&m.source).is_ok()).cloned().collect();
            let filtered = VbaProject::from_source_modules(valid);
            VbaProgram::compile_project(&filtered).unwrap_or_else(|_| VbaProgram::empty())
        }
    }
}

fn messages_json(messages: &[VbaMessage]) -> Json {
    Json::Array(
        messages
            .iter()
            .map(|m| json!({"prompt": m.prompt, "title": m.title, "buttons": m.buttons}))
            .collect(),
    )
}

fn trust(s: &mut Session, p: &Json) -> Result<Json> {
    let trusted = parse_optional_bool("vba.trust", p, "trusted", true)?;
    let run_open = parse_optional_bool("vba.trust", p, "runOpen", true)?;
    let was_trusted = s.doc()?.wb.is_macros_trusted();
    {
        let d = s.doc_mut()?;
        let next_trust = if trusted { MacroTrust::Trusted } else { MacroTrust::Untrusted };
        let wb = Arc::make_mut(&mut d.wb);
        wb.set_macro_trust(next_trust);
        d.calc.recalc_all(wb);
        d.revision += 1;
    }
    let open = if trusted && !was_trusted && run_open {
        fire_workbook_open(s, true)?
    } else {
        OpenEventOutcome::default()
    };
    Ok(json!({
        "trusted": trusted,
        "messages": messages_json(&open.messages),
        "debugOutput": open.debug_output,
    }))
}

fn list(s: &mut Session, _: &Json) -> Result<Json> {
    let d = s.doc()?;
    let trusted = d.wb.is_macros_trusted();
    let Some(project) = d.wb.vba_project.as_deref() else {
        return Ok(json!({
            "hasProject": false,
            "trusted": trusted,
            "modules": [],
            "subs": [],
            "functions": [],
        }));
    };
    let program = compile_lenient(project);
    let modules: Vec<Json> = project
        .modules
        .iter()
        .map(|m| {
            json!({
                "name": m.name,
                "kind": module_kind_str(m.kind, &m.source),
                "source": m.source,
            })
        })
        .collect();
    let subs: Vec<Json> = program
        .public_subs()
        .into_iter()
        .map(|sub| json!({"name": sub.name, "module": sub.module}))
        .collect();
    let functions: Vec<Json> = program
        .public_udfs()
        .into_iter()
        .map(|u| json!({"name": u.name, "module": u.module, "minArgs": u.min_args, "maxArgs": u.max_args}))
        .collect();
    Ok(json!({
        "hasProject": true,
        "trusted": trusted,
        "modules": modules,
        "subs": subs,
        "functions": functions,
    }))
}

fn parse_inputs_param(p: &Json) -> Result<Vec<String>> {
    match p.get("inputs") {
        None | Some(Json::Null) => Ok(Vec::new()),
        Some(Json::Array(items)) => {
            let mut out = Vec::with_capacity(items.len());
            for item in items {
                let text = item.as_str().ok_or_else(|| bad("vba.run", "`inputs` entries must be strings"))?;
                out.push(text.to_string());
            }
            Ok(out)
        }
        Some(_) => Err(bad("vba.run", "`inputs` must be an array of strings")),
    }
}

fn parse_max_instructions(p: &Json) -> Result<u64> {
    match p.get("maxInstructions") {
        None | Some(Json::Null) => Ok(VmConfig::default().max_instructions),
        Some(v) => match v.as_u64() {
            Some(n) if n >= 1 => Ok(n),
            _ => Err(bad("vba.run", "`maxInstructions` must be a positive integer")),
        },
    }
}

struct VbaRunOutcome {
    messages: Vec<VbaMessage>,
    input_prompts: Vec<String>,
    debug_output: Vec<String>,
    instructions: u64,
    screen_updating: bool,
    enable_events: bool,
}

#[derive(Default)]
pub(crate) struct OpenEventOutcome {
    pub(crate) messages: Vec<VbaMessage>,
    pub(crate) debug_output: Vec<String>,
}

fn run(s: &mut Session, p: &Json) -> Result<Json> {
    let name = str_param(p, "name").map(str::trim).filter(|n| !n.is_empty()).ok_or_else(|| bad("vba.run", "missing `name`"))?.to_string();
    let inputs = parse_inputs_param(p)?;
    let max_instructions = parse_max_instructions(p)?;
    let approve = parse_optional_bool("vba.run", p, "approve", false)?;
    {
        let d = s.doc()?;
        if d.wb.vba_project.is_none() {
            return Err(EngineError::Other("This workbook has no VBA project.".into()));
        }
        if !d.wb.is_macros_trusted() && !approve {
            return Err(EngineError::Approve("This workbook's VBA macros are not trusted yet.".into()));
        }
    }
    let config = VmConfig { max_instructions, ..VmConfig::default() };
    let outcome = execute_vba_in_edit(s, approve, config, inputs, |program, vm| invoke_named_sub(program, vm, &name))?;
    Ok(json!({
        "name": name,
        "messages": messages_json(&outcome.messages),
        "inputPrompts": outcome.input_prompts,
        "debugOutput": outcome.debug_output,
        "instructions": outcome.instructions,
        "screenUpdating": outcome.screen_updating,
    }))
}

fn invoke_named_sub(_program: &VbaProgram, vm: &mut Vm<'_>, name: &str) -> std::result::Result<(), VbaError> {
    if let Some((module, proc_name)) = name.split_once('.') {
        return vm.call_module_sub(module, proc_name, &[]);
    }
    vm.call_sub(name, &[])
}

fn execute_vba_in_edit(
    s: &mut Session,
    approve: bool,
    config: VmConfig,
    inputs: Vec<String>,
    invoke: impl FnOnce(&VbaProgram, &mut Vm<'_>) -> std::result::Result<(), VbaError>,
) -> Result<VbaRunOutcome> {
    let title = s.doc()?.display_title();
    let active_sheet = s.doc()?.wb.active_sheet();
    let active_cell = s.doc()?.selection.active;
    let selection_range = s.doc()?.selection.current();
    let enable_events = s.vba_enable_events();
    let prev_event = s.in_vba_event;
    s.in_vba_event = true;
    let outcome = edit(s, |cx| {
        if !cx.wb.is_macros_trusted() && approve {
            cx.wb.set_macro_trust(MacroTrust::Trusted);
            cx.recalc_all = true;
        }
        let project = cx.wb.vba_project.clone().ok_or_else(|| EngineError::Other("This workbook has no VBA project.".into()))?;
        let program = VbaProgram::compile_project(&project).map_err(|e| EngineError::Other(e.to_string()))?;
        let mut host = EngineVbaHost::with_context(&mut cx.wb, title, active_sheet, active_cell, selection_range, enable_events).with_inputs(inputs);
        let instructions = {
            let mut vm = Vm::new(&program, &mut host, config).map_err(|e| EngineError::Other(e.to_string()))?;
            invoke(&program, &mut vm).map_err(|e| EngineError::Other(e.to_string()))?;
            vm.instructions_executed()
        };
        let messages = host.take_messages();
        let input_prompts = host.take_input_prompts();
        let debug_output = host.take_debug_output();
        let screen_updating = host.screen_updating();
        let next_enable_events = host.enable_events();
        let dirty = host.take_dirty_cells();
        let had_structural = host.had_structural();
        let needs_full = host.needs_commit_full_recalc();
        let final_sheet = host.active_sheet_index();
        let final_cell = host.active_cell();
        let final_sel = host.selection_range();
        drop(host);
        cx.changed.extend(dirty);
        if had_structural {
            cx.structural = true;
        }
        if needs_full {
            cx.recalc_all = true;
        }
        cx.wb.set_active_sheet(final_sheet);
        if final_cell != active_cell || final_sel != selection_range {
            *cx.sel = Selection { active: final_cell, anchor: final_sel.start, ranges: vec![final_sel] };
        }
        Ok(VbaRunOutcome {
            messages,
            input_prompts,
            debug_output,
            instructions,
            screen_updating,
            enable_events: next_enable_events,
        })
    });
    s.in_vba_event = prev_event;
    let outcome = outcome?;
    s.set_vba_enable_events(outcome.enable_events);
    Ok(outcome)
}

fn set_module(s: &mut Session, p: &Json) -> Result<Json> {
    let name = str_param(p, "name").map(str::trim).filter(|n| !n.is_empty()).ok_or_else(|| bad("vba.setModule", "missing `name`"))?.to_string();
    if name.chars().any(|c| c.is_control() || matches!(c, '/' | '\\' | ':' | '*' | '?' | '"' | '<' | '>' | '|')) {
        return Err(bad("vba.setModule", "module name contains invalid characters"));
    }
    let source = str_param(p, "source").ok_or_else(|| bad("vba.setModule", "missing `source`"))?.to_string();
    if source.len() > MAX_MODULE_SOURCE_BYTES {
        return Err(bad("vba.setModule", "module source exceeds size limit"));
    }
    let requested_kind = match p.get("kind") {
        None | Some(Json::Null) => None,
        Some(Json::String(raw)) => Some(parse_module_kind(raw).ok_or_else(|| bad("vba.setModule", format!("unknown module kind `{raw}`")))?),
        Some(_) => return Err(bad("vba.setModule", "`kind` must be a string")),
    };
    let modules = edit(s, |cx| {
        let base = cx.wb.vba_project.as_deref().cloned().unwrap_or_else(|| VbaProject::from_source_modules(Vec::new()));
        let kind = requested_kind
            .or_else(|| base.modules.iter().find(|m| m.name.eq_ignore_ascii_case(&name)).map(|m| m.kind))
            .unwrap_or_else(|| if name.eq_ignore_ascii_case("ThisWorkbook") { ModuleKind::Document } else { ModuleKind::Standard });
        let updated = base.with_updated_module(&name, kind, source.clone()).map_err(|e| EngineError::Other(e.to_string()))?;
        let count = updated.modules.len();
        cx.wb.vba_project = Some(Arc::new(updated));
        cx.recalc_all = true;
        Ok(count)
    })?;
    Ok(json!({
        "name": name,
        "modules": modules,
    }))
}

/// Runs `ThisWorkbook.Workbook_Open` if the active workbook is trusted, events are enabled, and the
/// procedure exists. When `undoable` is true, mutations are wrapped in a single `"Workbook_Open"`
/// undo group.
pub(crate) fn fire_workbook_open(s: &mut Session, undoable: bool) -> Result<OpenEventOutcome> {
    if s.in_vba_event || !s.vba_enable_events() || s.journal_paused != 0 {
        return Ok(OpenEventOutcome::default());
    }
    let should_run = {
        let Ok(d) = s.doc() else { return Ok(OpenEventOutcome::default()) };
        if !d.wb.is_macros_trusted() {
            return Ok(OpenEventOutcome::default());
        }
        let Some(project) = d.wb.vba_project.as_deref() else { return Ok(OpenEventOutcome::default()) };
        let prog = compile_lenient(project);
        prog.has_module_proc("ThisWorkbook", "Workbook_Open")
    };
    if !should_run {
        return Ok(OpenEventOutcome::default());
    }
    let run_fn = |s: &mut Session| {
        execute_vba_in_edit(s, false, VmConfig::default(), Vec::new(), |_, vm| vm.call_module_sub("ThisWorkbook", "Workbook_Open", &[]))
            .map(|o| OpenEventOutcome { messages: o.messages, debug_output: o.debug_output })
    };
    if undoable { s.grouped("Workbook_Open", run_fn) } else { run_fn(s) }
}

/// Finds the VBA module name holding a `Worksheet_Change` handler for `sheet_idx`, if any.
fn find_worksheet_change_module(wb: &gridcraft_model::Workbook, program: &VbaProgram, sheet_idx: usize) -> Option<String> {
    let sh = wb.sheet(sheet_idx)?;
    if program.has_module_proc(&sh.name, "Worksheet_Change") {
        return Some(sh.name.clone());
    }
    let fallback = format!("Sheet{}", sheet_idx + 1);
    if !fallback.eq_ignore_ascii_case(&sh.name)
        && wb.sheet_index(&fallback).is_none()
        && program
            .modules
            .iter()
            .any(|m| m.kind == ModuleKind::Document && m.name.eq_ignore_ascii_case(&fallback))
        && program.has_module_proc(&fallback, "Worksheet_Change")
    {
        return Some(fallback);
    }
    None
}

/// Runs `Worksheet_Change(Target)` after a cell edit on `sheet_idx` when macros are trusted,
/// events are enabled, and we are not already inside a VBA event handler.
pub(crate) fn maybe_fire_worksheet_change(s: &mut Session, sheet_idx: usize, target: RangeRef) {
    if s.in_vba_event || !s.vba_enable_events() || s.journal_paused != 0 {
        return;
    }
    let module_name = {
        let Ok(d) = s.doc() else { return };
        if !d.wb.is_macros_trusted() {
            return;
        }
        let Some(project) = d.wb.vba_project.as_deref() else { return };
        let prog = compile_lenient(project);
        find_worksheet_change_module(&d.wb, &prog, sheet_idx)
    };
    let Some(module_name) = module_name else { return };
    let title = match s.doc() {
        Ok(d) => d.display_title(),
        Err(_) => return,
    };
    let active_cell = s.doc().map(|d| d.selection.active).unwrap_or_default();
    let selection_range = s.doc().map(|d| d.selection.current()).unwrap_or_default();
    let enable_events = s.vba_enable_events();
    let prev_event = s.in_vba_event;
    s.in_vba_event = true;
    let res = edit(s, |cx| {
        let project = cx.wb.vba_project.clone().ok_or_else(|| EngineError::Other("no VBA project".into()))?;
        let program = compile_lenient(&project);
        let mut host = EngineVbaHost::with_context(&mut cx.wb, title, sheet_idx, active_cell, selection_range, enable_events);
        let target_handle = host.range_handle(sheet_idx, target).map_err(|e| EngineError::Other(e.to_string()))?;
        {
            let mut vm = Vm::new(&program, &mut host, VmConfig::default()).map_err(|e| EngineError::Other(e.to_string()))?;
            vm.call_module_sub(&module_name, "Worksheet_Change", &[Variant::Object(target_handle)])
                .map_err(|e| EngineError::Other(e.to_string()))?;
        }
        let messages = host.take_messages();
        let next_enable_events = host.enable_events();
        let dirty = host.take_dirty_cells();
        let had_structural = host.had_structural();
        let needs_full = host.needs_commit_full_recalc();
        drop(host);
        cx.changed.extend(dirty);
        if had_structural {
            cx.structural = true;
        }
        if needs_full {
            cx.recalc_all = true;
        }
        Ok((messages, next_enable_events))
    });
    s.in_vba_event = prev_event;
    match res {
        Ok((messages, next_enable_events)) => {
            s.set_vba_enable_events(next_enable_events);
            for m in messages {
                s.ui_requests.push(crate::UiRequest::Message(m.prompt));
            }
        }
        Err(e) => {
            s.ui_requests.push(crate::UiRequest::Message(format!("Worksheet_Change error: {e}")));
        }
    }
}
