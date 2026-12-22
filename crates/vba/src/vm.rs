//! Flattened bytecode-like IR compiler and instruction-budgeted tree-walk/CFG VM for VBA.

use std::collections::{HashMap, HashSet};

use crate::ast::{
    BinaryOp, CallArg, CaseArm, ConstDecl, EnumDecl, ErrorAction, ExitKind, Expr, ParsedModule, PassMode, PrintItem, PrintSep, ProcDecl,
    ProcKind, ResumeTarget, Stmt, UnaryOp, VarDecl, Visibility,
};
use crate::error::VbaError;
use crate::host::{NoOpHost, VbaHost};
use crate::objects::{BuiltinObjects, NamedArg};
use crate::ovba::{ModuleKind, VbaProject};
use crate::parser::parse_module;
use crate::stdlib::{call_stdlib, is_stdlib, lookup_constant};
use crate::variant::{CmpOp, ObjectHandle, Variant, VbaArray};

/// Sandbox security policy restricting dangerous OS, filesystem, and external COM APIs in [`Vm`].
/// Defaults to strict sandboxing (`allow_shell = false`, `allow_file_io = false`, `allow_unsafe_com = false`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct VbaPolicy {
    pub allow_shell: bool,
    pub allow_file_io: bool,
    pub allow_unsafe_com: bool,
}

impl Default for VbaPolicy {
    fn default() -> Self {
        Self::strict()
    }
}

impl VbaPolicy {
    /// Strict safe sandbox policy blocking shell execution, filesystem I/O, and unsafe COM ProgIDs.
    pub const fn strict() -> Self {
        Self { allow_shell: false, allow_file_io: false, allow_unsafe_com: false }
    }
}

/// Runtime configuration for [`Vm`].
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct VmConfig {
    /// Maximum number of VM instructions executed across a single top-level entry call.
    pub max_instructions: u64,
    /// Maximum nested procedure call depth.
    pub max_call_depth: usize,
    /// Sandbox security policy restricting dangerous VBA APIs.
    pub policy: VbaPolicy,
}

impl Default for VmConfig {
    fn default() -> Self {
        Self { max_instructions: 100_000, max_call_depth: 128, policy: VbaPolicy::default() }
    }
}

impl VmConfig {
    pub const fn with_max_instructions(mut self, max_instructions: u64) -> Self {
        self.max_instructions = max_instructions;
        self
    }

    pub const fn with_policy(mut self, policy: VbaPolicy) -> Self {
        self.policy = policy;
        self
    }
}

/// Metadata for a public VBA `Function` exposed to worksheet formulas as a UDF.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct UdfInfo {
    pub name: String,
    pub module: String,
    pub min_args: usize,
    pub max_args: usize,
}

/// Metadata for a public runnable VBA `Sub` (0 required parameters) exposed in `Alt+F8`.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct SubInfo {
    pub name: String,
    pub module: String,
}

/// Compiled VBA project ready for repeated UDF or macro invocations without re-parsing.
#[derive(Clone, Debug, Default)]
pub struct VbaProgram {
    pub modules: Vec<CompiledModule>,
    /// Case-insensitive procedure index: lowercase name -> `(module_idx, proc_idx)`.
    procs: HashMap<String, Vec<(usize, usize)>>,
}

#[derive(Clone, Debug)]
pub struct CompiledModule {
    pub name: String,
    pub kind: ModuleKind,
    pub option_base: i64,
    pub option_explicit: bool,
    pub vars: Vec<VarDecl>,
    pub consts: Vec<ConstDecl>,
    pub enums: Vec<EnumDecl>,
    pub procs: Vec<CompiledProc>,
}

#[derive(Clone, Debug)]
pub struct CompiledProc {
    pub decl: ProcDecl,
    pub ops: Vec<Op>,
    pub labels: HashMap<String, usize>,
    pub end_pc: usize,
}

#[derive(Clone, Debug)]
pub enum Op {
    Dim(VarDecl),
    ReDim { preserve: bool, decl: VarDecl },
    Const(ConstDecl),
    Assign { target: Expr, value: Expr, is_set: bool },
    Call { callee: Expr, args: Vec<CallArg> },
    DebugPrint(Vec<PrintItem>),
    EvalToSlot { slot: String, expr: Expr },
    Jump(usize),
    JumpIfFalse { cond: Expr, target: usize },
    JumpIfCase { slot: String, arms: Vec<CaseArm>, target: usize },
    ForInit { var: String, start: Expr, end: Expr, step: Option<Expr>, end_slot: String, step_slot: String },
    ForCheck { var: String, end_slot: String, step_slot: String, exit_pc: usize },
    ForStep { var: String, step_slot: String, head_pc: usize },
    ForEachInit { var: String, iter: Expr, items_slot: String, idx_slot: String, exit_pc: usize },
    ForEachNext { var: String, items_slot: String, idx_slot: String, exit_pc: usize },
    PushWith(Expr),
    PopWith,
    OnError(ErrorAction),
    Resume(ResumeTarget),
    TruncateWith(usize),
}

impl VbaProgram {
    /// Creates an empty compiled VBA program.
    pub fn empty() -> Self {
        Self::default()
    }

    /// Parses and compiles every module inside a [`VbaProject`].
    pub fn compile_project(project: &VbaProject) -> Result<Self, VbaError> {
        let mut modules = Vec::with_capacity(project.modules.len());
        for m in &project.modules {
            let parsed = parse_module(&m.source)?;
            modules.push(compile_module(m.name.clone(), m.kind, parsed)?);
        }
        Ok(build_program(modules))
    }

    /// Parses and compiles a single standalone standard VBA module source string.
    pub fn compile_source(source: &str) -> Result<Self, VbaError> {
        let parsed = parse_module(source)?;
        let module = compile_module("Module1".to_string(), ModuleKind::Standard, parsed)?;
        Ok(build_program(vec![module]))
    }

    /// Lists all `Public Function` procedures in `Standard` modules eligible as worksheet UDFs.
    pub fn public_udfs(&self) -> Vec<UdfInfo> {
        let mut out = Vec::new();
        for m in &self.modules {
            if m.kind != ModuleKind::Standard {
                continue;
            }
            for p in &m.procs {
                if p.decl.kind == ProcKind::Function && p.decl.visibility == Visibility::Public {
                    let min_args = p.decl.params.iter().filter(|param| !param.optional && !param.is_param_array).count();
                    let max_args = if p.decl.params.last().is_some_and(|param| param.is_param_array) {
                        usize::MAX
                    } else {
                        p.decl.params.len()
                    };
                    out.push(UdfInfo { name: p.decl.name.clone(), module: m.name.clone(), min_args, max_args });
                }
            }
        }
        out
    }

    /// Lists all `Public Sub` procedures with 0 required parameters, suitable for `Alt+F8`.
    pub fn public_subs(&self) -> Vec<SubInfo> {
        let mut out = Vec::new();
        for m in &self.modules {
            for p in &m.procs {
                if p.decl.kind == ProcKind::Sub
                    && p.decl.visibility == Visibility::Public
                    && p.decl.params.iter().all(|param| param.optional || param.is_param_array)
                {
                    out.push(SubInfo { name: p.decl.name.clone(), module: m.name.clone() });
                }
            }
        }
        out
    }

    /// Finds a procedure (public or private) in a specific named module (both case-insensitive).
    pub fn find_module_proc(&self, module: &str, name: &str) -> Option<(usize, usize)> {
        let mi = self.modules.iter().position(|m| m.name.eq_ignore_ascii_case(module))?;
        let pi = self.modules[mi].procs.iter().position(|p| p.decl.name.eq_ignore_ascii_case(name))?;
        Some((mi, pi))
    }

    /// Returns `true` if `module` contains a procedure named `name` (case-insensitive, any visibility).
    pub fn has_module_proc(&self, module: &str, name: &str) -> bool {
        self.find_module_proc(module, name).is_some()
    }

    /// Finds a public standard-module UDF by name (case-insensitive).
    pub fn find_public_udf(&self, name: &str) -> Option<(usize, usize)> {
        let list = self.procs.get(&name.to_ascii_lowercase())?;
        list.iter().copied().find(|&(mi, pi)| {
            let m = &self.modules[mi];
            let p = &m.procs[pi];
            m.kind == ModuleKind::Standard && p.decl.kind == ProcKind::Function && p.decl.visibility == Visibility::Public
        })
    }

    fn resolve_proc(&self, caller_module: Option<usize>, name: &str) -> Option<(usize, usize)> {
        let list = self.procs.get(&name.to_ascii_lowercase())?;
        if let Some(cm) = caller_module
            && let Some(found) = list.iter().copied().find(|&(mi, _)| mi == cm)
        {
            return Some(found);
        }
        list.iter().copied().find(|&(mi, pi)| self.modules[mi].procs[pi].decl.visibility == Visibility::Public).or_else(|| list.first().copied())
    }
}

fn build_program(modules: Vec<CompiledModule>) -> VbaProgram {
    let mut procs: HashMap<String, Vec<(usize, usize)>> = HashMap::new();
    for (mi, m) in modules.iter().enumerate() {
        for (pi, p) in m.procs.iter().enumerate() {
            procs.entry(p.decl.name.to_ascii_lowercase()).or_default().push((mi, pi));
        }
    }
    VbaProgram { modules, procs }
}

fn compile_module(name: String, kind: ModuleKind, parsed: ParsedModule) -> Result<CompiledModule, VbaError> {
    let mut procs = Vec::with_capacity(parsed.procs.len());
    for decl in parsed.procs {
        procs.push(lower_proc(decl)?);
    }
    Ok(CompiledModule {
        name,
        kind,
        option_base: parsed.option_base,
        option_explicit: parsed.option_explicit,
        vars: parsed.vars,
        consts: parsed.consts,
        enums: parsed.enums,
        procs,
    })
}

struct Lowerer {
    kind: ProcKind,
    ops: Vec<Op>,
    labels: HashMap<String, usize>,
    temp_counter: usize,
    with_depth: usize,
    loop_exits: Vec<(Option<usize>, usize, Vec<usize>)>,
    proc_exits: Vec<usize>,
    pending_gotos: Vec<(usize, String)>,
}

impl Lowerer {
    fn new(kind: ProcKind) -> Self {
        Self {
            kind,
            ops: Vec::new(),
            labels: HashMap::new(),
            temp_counter: 0,
            with_depth: 0,
            loop_exits: Vec::new(),
            proc_exits: Vec::new(),
            pending_gotos: Vec::new(),
        }
    }

    fn fresh_slot(&mut self, prefix: &str) -> String {
        self.temp_counter += 1;
        format!("__vba_{prefix}_{}", self.temp_counter)
    }

    fn emit(&mut self, op: Op) -> usize {
        let idx = self.ops.len();
        self.ops.push(op);
        idx
    }

    fn lower_block(&mut self, stmts: &[Stmt]) -> Result<(), VbaError> {
        for stmt in stmts {
            self.lower_stmt(stmt)?;
        }
        Ok(())
    }

    fn lower_stmt(&mut self, stmt: &Stmt) -> Result<(), VbaError> {
        match stmt {
            Stmt::Dim(decls) => {
                for d in decls {
                    self.emit(Op::Dim(d.clone()));
                }
            }
            Stmt::ReDim { preserve, decls } => {
                for d in decls {
                    self.emit(Op::ReDim { preserve: *preserve, decl: d.clone() });
                }
            }
            Stmt::Const(decls) => {
                for d in decls {
                    self.emit(Op::Const(d.clone()));
                }
            }
            Stmt::Assign { target, value, is_set } => {
                self.emit(Op::Assign { target: target.clone(), value: value.clone(), is_set: *is_set });
            }
            Stmt::Call { callee, args } => {
                self.emit(Op::Call { callee: callee.clone(), args: args.clone() });
            }
            Stmt::DebugPrint(items) => {
                self.emit(Op::DebugPrint(items.clone()));
            }
            Stmt::Label(name) => {
                self.labels.insert(name.to_ascii_lowercase(), self.ops.len());
            }
            Stmt::GoTo(label) => {
                let pc = self.emit(Op::Jump(usize::MAX));
                self.pending_gotos.push((pc, label.to_ascii_lowercase()));
            }
            Stmt::OnError(action) => {
                self.emit(Op::OnError(action.clone()));
            }
            Stmt::Resume(target) => {
                self.emit(Op::Resume(target.clone()));
            }
            Stmt::If { branches, else_body } => self.lower_if(branches, else_body)?,
            Stmt::For { var, start, end, step, body } => self.lower_for(var, start, end, step.as_ref(), body)?,
            Stmt::ForEach { var, iter, body } => self.lower_for_each(var, iter, body)?,
            Stmt::Do { pre_cond, post_cond, body } => self.lower_do(pre_cond.as_ref(), post_cond.as_ref(), body)?,
            Stmt::Select { expr, cases, else_body } => self.lower_select(expr, cases, else_body)?,
            Stmt::With { expr, body } => self.lower_with(expr, body)?,
            Stmt::Exit(kind) => self.lower_exit(*kind)?,
        }
        Ok(())
    }

    fn lower_if(&mut self, branches: &[(Expr, Vec<Stmt>)], else_body: &[Stmt]) -> Result<(), VbaError> {
        let mut end_jumps = Vec::new();
        for (cond, body) in branches {
            let j_false = self.emit(Op::JumpIfFalse { cond: cond.clone(), target: usize::MAX });
            self.lower_block(body)?;
            let j_end = self.emit(Op::Jump(usize::MAX));
            end_jumps.push(j_end);
            let next_pc = self.ops.len();
            if let Op::JumpIfFalse { target, .. } = &mut self.ops[j_false] {
                *target = next_pc;
            }
        }
        self.lower_block(else_body)?;
        let end_pc = self.ops.len();
        for j in end_jumps {
            if let Op::Jump(target) = &mut self.ops[j] {
                *target = end_pc;
            }
        }
        Ok(())
    }

    fn lower_for(&mut self, var: &str, start: &Expr, end: &Expr, step: Option<&Expr>, body: &[Stmt]) -> Result<(), VbaError> {
        let end_slot = self.fresh_slot("for_end");
        let step_slot = self.fresh_slot("for_step");
        self.emit(Op::ForInit {
            var: var.to_string(),
            start: start.clone(),
            end: end.clone(),
            step: step.cloned(),
            end_slot: end_slot.clone(),
            step_slot: step_slot.clone(),
        });
        let head_pc = self.ops.len();
        let check_pc = self.emit(Op::ForCheck { var: var.to_string(), end_slot, step_slot: step_slot.clone(), exit_pc: usize::MAX });
        self.loop_exits.push((Some(0), self.with_depth, Vec::new()));
        self.lower_block(body)?;
        self.emit(Op::ForStep { var: var.to_string(), step_slot, head_pc });
        let exit_pc = self.ops.len();
        if let Op::ForCheck { exit_pc: ep, .. } = &mut self.ops[check_pc] {
            *ep = exit_pc;
        }
        self.patch_loop_exits(exit_pc);
        Ok(())
    }

    fn lower_for_each(&mut self, var: &str, iter: &Expr, body: &[Stmt]) -> Result<(), VbaError> {
        let items_slot = self.fresh_slot("fe_items");
        let idx_slot = self.fresh_slot("fe_idx");
        let init_pc = self.emit(Op::ForEachInit {
            var: var.to_string(),
            iter: iter.clone(),
            items_slot: items_slot.clone(),
            idx_slot: idx_slot.clone(),
            exit_pc: usize::MAX,
        });
        let head_pc = self.ops.len();
        let next_pc = self.emit(Op::ForEachNext { var: var.to_string(), items_slot, idx_slot, exit_pc: usize::MAX });
        self.loop_exits.push((Some(0), self.with_depth, Vec::new()));
        self.lower_block(body)?;
        self.emit(Op::Jump(head_pc));
        let exit_pc = self.ops.len();
        if let Op::ForEachInit { exit_pc: ep, .. } = &mut self.ops[init_pc] {
            *ep = exit_pc;
        }
        if let Op::ForEachNext { exit_pc: ep, .. } = &mut self.ops[next_pc] {
            *ep = exit_pc;
        }
        self.patch_loop_exits(exit_pc);
        Ok(())
    }

    fn lower_do(&mut self, pre: Option<&(bool, Expr)>, post: Option<&(bool, Expr)>, body: &[Stmt]) -> Result<(), VbaError> {
        let head_pc = self.ops.len();
        let mut pre_exit = None;
        if let Some((want_while, cond)) = pre {
            let check = if *want_while { cond.clone() } else { Expr::Unary { op: UnaryOp::Not, expr: Box::new(cond.clone()) } };
            pre_exit = Some(self.emit(Op::JumpIfFalse { cond: check, target: usize::MAX }));
        }
        self.loop_exits.push((Some(1), self.with_depth, Vec::new()));
        self.lower_block(body)?;
        if let Some((want_while, cond)) = post {
            let check = if *want_while { cond.clone() } else { Expr::Unary { op: UnaryOp::Not, expr: Box::new(cond.clone()) } };
            let j_exit = self.emit(Op::JumpIfFalse { cond: check, target: usize::MAX });
            self.emit(Op::Jump(head_pc));
            let exit_pc = self.ops.len();
            if let Op::JumpIfFalse { target, .. } = &mut self.ops[j_exit] {
                *target = exit_pc;
            }
            self.patch_loop_exits(exit_pc);
        } else {
            self.emit(Op::Jump(head_pc));
            let exit_pc = self.ops.len();
            if let Some(pe) = pre_exit
                && let Op::JumpIfFalse { target, .. } = &mut self.ops[pe]
            {
                *target = exit_pc;
            }
            self.patch_loop_exits(exit_pc);
        }
        Ok(())
    }

    fn lower_select(&mut self, expr: &Expr, cases: &[(Vec<CaseArm>, Vec<Stmt>)], else_body: &[Stmt]) -> Result<(), VbaError> {
        let slot = self.fresh_slot("sel");
        self.emit(Op::EvalToSlot { slot: slot.clone(), expr: expr.clone() });
        let mut end_jumps = Vec::new();
        for (arms, body) in cases {
            let j_false = self.emit(Op::JumpIfCase { slot: slot.clone(), arms: arms.clone(), target: usize::MAX });
            self.lower_block(body)?;
            end_jumps.push(self.emit(Op::Jump(usize::MAX)));
            let next_pc = self.ops.len();
            if let Op::JumpIfCase { target, .. } = &mut self.ops[j_false] {
                *target = next_pc;
            }
        }
        self.lower_block(else_body)?;
        let end_pc = self.ops.len();
        for j in end_jumps {
            if let Op::Jump(target) = &mut self.ops[j] {
                *target = end_pc;
            }
        }
        Ok(())
    }

    fn lower_with(&mut self, expr: &Expr, body: &[Stmt]) -> Result<(), VbaError> {
        self.emit(Op::PushWith(expr.clone()));
        self.with_depth += 1;
        self.lower_block(body)?;
        self.with_depth -= 1;
        self.emit(Op::PopWith);
        Ok(())
    }

    fn lower_exit(&mut self, kind: ExitKind) -> Result<(), VbaError> {
        match kind {
            ExitKind::Sub | ExitKind::Function => {
                let want = if self.kind == ProcKind::Sub { ExitKind::Sub } else { ExitKind::Function };
                if kind != want {
                    return Err(VbaError::Parse { line: 0, col: 0, message: "Exit Sub/Function mismatch".into() });
                }
                let pc = self.emit(Op::Jump(usize::MAX));
                self.proc_exits.push(pc);
            }
            ExitKind::For | ExitKind::Do => {
                let want_kind = if kind == ExitKind::For { 0 } else { 1 };
                let Some(pos) = self.loop_exits.iter().rposition(|(k, _, _)| *k == Some(want_kind)) else {
                    return Err(VbaError::Parse { line: 0, col: 0, message: "Exit For/Do outside loop".into() });
                };
                let target_with = self.loop_exits[pos].1;
                if self.with_depth > target_with {
                    self.emit(Op::TruncateWith(target_with));
                }
                let pc = self.emit(Op::Jump(usize::MAX));
                self.loop_exits[pos].2.push(pc);
            }
        }
        Ok(())
    }

    fn patch_loop_exits(&mut self, exit_pc: usize) {
        if let Some((_, _, pcs)) = self.loop_exits.pop() {
            for pc in pcs {
                if let Op::Jump(target) = &mut self.ops[pc] {
                    *target = exit_pc;
                }
            }
        }
    }
}

fn lower_proc(decl: ProcDecl) -> Result<CompiledProc, VbaError> {
    let mut low = Lowerer::new(decl.kind);
    low.lower_block(&decl.body)?;
    let end_pc = low.ops.len();
    for pc in low.proc_exits {
        if let Op::Jump(target) = &mut low.ops[pc] {
            *target = end_pc;
        }
    }
    for (pc, label) in low.pending_gotos {
        let Some(&target_pc) = low.labels.get(&label) else {
            return Err(VbaError::Parse { line: decl.span.line, col: decl.span.col, message: format!("label `{label}` not defined") });
        };
        if let Op::Jump(target) = &mut low.ops[pc] {
            *target = target_pc;
        }
    }
    Ok(CompiledProc { decl, ops: low.ops, labels: low.labels, end_pc })
}

#[derive(Clone, Debug)]
enum ErrorHandler {
    None,
    ResumeNext,
    Label(usize),
}

struct Frame {
    module_idx: usize,
    proc_idx: usize,
    pc: usize,
    vars: HashMap<String, usize>,
    missing_params: HashSet<String>,
    with_stack: Vec<ObjectHandle>,
    error_handler: ErrorHandler,
    last_err_pc: Option<usize>,
    last_err_next_pc: Option<usize>,
}

struct PassedArg {
    slot: Option<usize>,
    value: Option<Variant>,
}

type EnumTable = HashMap<String, (Visibility, HashMap<String, i64>)>;

/// Pure-Rust VBA virtual machine with instruction-count budgeting and decoupled [`VbaHost`].
pub struct Vm<'a> {
    program: &'a VbaProgram,
    host: &'a mut dyn VbaHost,
    config: VmConfig,
    builtins: BuiltinObjects,
    slots: Vec<Variant>,
    module_vars: Vec<HashMap<String, usize>>,
    module_enums: Vec<EnumTable>,
    instructions: u64,
    call_depth: usize,
    err_number: u32,
    err_description: String,
    rng_seed: u32,
    last_rnd: f64,
}

/// Evaluates a single public VBA UDF against [`NoOpHost`] (or a provided host).
pub fn eval_udf(program: &VbaProgram, host: &mut dyn VbaHost, name: &str, args: &[Variant], config: VmConfig) -> Result<Variant, VbaError> {
    let (mi, pi) = program.find_public_udf(name).ok_or_else(|| VbaError::ProcNotFound(name.to_string()))?;
    let mut vm = Vm::new(program, host, config)?;
    let call_args: Vec<PassedArg> = args.iter().cloned().map(|v| PassedArg { slot: None, value: Some(v) }).collect();
    vm.invoke_proc(mi, pi, call_args)
}

/// Convenience helper evaluating a standalone VBA source string's `Function` with [`NoOpHost`].
pub fn run_source_function(source: &str, name: &str, args: &[Variant]) -> Result<Variant, VbaError> {
    let program = VbaProgram::compile_source(source)?;
    let mut host = NoOpHost;
    eval_udf(&program, &mut host, name, args, VmConfig::default())
}

impl<'a> Vm<'a> {
    pub fn new(program: &'a VbaProgram, host: &'a mut dyn VbaHost, config: VmConfig) -> Result<Self, VbaError> {
        let mut vm = Self {
            program,
            host,
            config,
            builtins: BuiltinObjects::new(),
            slots: Vec::new(),
            module_vars: vec![HashMap::new(); program.modules.len()],
            module_enums: vec![HashMap::new(); program.modules.len()],
            instructions: 0,
            call_depth: 0,
            err_number: 0,
            err_description: String::new(),
            rng_seed: 0x0005_0000,
            last_rnd: 0.0,
        };
        vm.init_module_globals()?;
        Ok(vm)
    }

    pub fn instructions_executed(&self) -> u64 {
        self.instructions
    }

    pub fn call_function(&mut self, name: &str, args: &[Variant]) -> Result<Variant, VbaError> {
        let (mi, pi) = self.program.resolve_proc(None, name).ok_or_else(|| VbaError::ProcNotFound(name.to_string()))?;
        let call_args = args.iter().cloned().map(|v| PassedArg { slot: None, value: Some(v) }).collect();
        self.invoke_proc(mi, pi, call_args)
    }

    pub fn call_sub(&mut self, name: &str, args: &[Variant]) -> Result<(), VbaError> {
        let _ = self.call_function(name, args)?;
        Ok(())
    }

    /// Invokes a `Sub` (public or private) inside a specific module, e.g. `ThisWorkbook.Workbook_Open`
    /// or `Sheet1.Worksheet_Change(Target)`.
    pub fn call_module_sub(&mut self, module: &str, name: &str, args: &[Variant]) -> Result<(), VbaError> {
        let (mi, pi) = self
            .program
            .find_module_proc(module, name)
            .ok_or_else(|| VbaError::ProcNotFound(format!("{module}.{name}")))?;
        let call_args = args.iter().cloned().map(|v| PassedArg { slot: None, value: Some(v) }).collect();
        let _ = self.invoke_proc(mi, pi, call_args)?;
        Ok(())
    }

    fn alloc_slot(&mut self, val: Variant) -> usize {
        let idx = self.slots.len();
        self.slots.push(val);
        idx
    }

    fn init_module_globals(&mut self) -> Result<(), VbaError> {
        for mi in 0..self.program.modules.len() {
            let vars = self.program.modules[mi].vars.clone();
            let consts = self.program.modules[mi].consts.clone();
            let enums = self.program.modules[mi].enums.clone();
            let option_base = self.program.modules[mi].option_base;
            for c in consts {
                let val = self.eval_const_expr(mi, &c.value)?;
                let slot = self.alloc_slot(val);
                self.module_vars[mi].insert(c.name.to_ascii_lowercase(), slot);
            }
            for e in enums {
                self.init_enum_decl(mi, &e)?;
            }
            for v in vars {
                let val = self.default_var_value(&v, option_base, None)?;
                let slot = self.alloc_slot(val);
                self.module_vars[mi].insert(v.name.to_ascii_lowercase(), slot);
            }
        }
        Ok(())
    }

    fn init_enum_decl(&mut self, mi: usize, decl: &EnumDecl) -> Result<(), VbaError> {
        let mut next_val: i64 = 0;
        let mut members_map = HashMap::new();
        for member in &decl.members {
            let val = match &member.value {
                Some(expr) => self.eval_const_expr(mi, expr)?.to_i64()?,
                None => next_val,
            };
            next_val = val.wrapping_add(1);
            let lower = member.name.to_ascii_lowercase();
            members_map.insert(lower.clone(), val);
            let slot = self.alloc_slot(Variant::Int(val));
            self.module_vars[mi].insert(lower, slot);
        }
        self.module_enums[mi].insert(decl.name.to_ascii_lowercase(), (decl.visibility, members_map));
        Ok(())
    }

    fn lookup_enum_member(&self, module_idx: usize, enum_name: &str, member: &str) -> Option<i64> {
        let en = enum_name.to_ascii_lowercase();
        let mem = member.to_ascii_lowercase();
        if let Some((_, members)) = self.module_enums[module_idx].get(&en)
            && let Some(&val) = members.get(&mem)
        {
            return Some(val);
        }
        for (mi, enums) in self.module_enums.iter().enumerate() {
            if mi != module_idx
                && let Some((Visibility::Public, members)) = enums.get(&en)
                && let Some(&val) = members.get(&mem)
            {
                return Some(val);
            }
        }
        None
    }

    fn is_enum_type(&self, type_name: &str) -> bool {
        let lower = type_name.to_ascii_lowercase();
        self.module_enums.iter().any(|enums| enums.contains_key(&lower))
    }

    fn eval_const_expr(&mut self, module_idx: usize, expr: &Expr) -> Result<Variant, VbaError> {
        let mut dummy = Frame {
            module_idx,
            proc_idx: 0,
            pc: 0,
            vars: HashMap::new(),
            missing_params: HashSet::new(),
            with_stack: Vec::new(),
            error_handler: ErrorHandler::None,
            last_err_pc: None,
            last_err_next_pc: None,
        };
        self.eval_expr_value(&mut dummy, expr)
    }

    fn invoke_proc(&mut self, mi: usize, pi: usize, passed: Vec<PassedArg>) -> Result<Variant, VbaError> {
        self.call_depth += 1;
        if self.call_depth > self.config.max_call_depth {
            self.call_depth -= 1;
            return Err(VbaError::CallDepthExceeded(self.config.max_call_depth));
        }
        let res = self.invoke_proc_inner(mi, pi, passed);
        self.call_depth -= 1;
        res
    }

    fn invoke_proc_inner(&mut self, mi: usize, pi: usize, passed: Vec<PassedArg>) -> Result<Variant, VbaError> {
        let proc_decl = self.program.modules[mi].procs[pi].decl.clone();
        let mut vars = HashMap::new();
        let mut missing_params = HashSet::new();
        let mut temp_frame = Frame {
            module_idx: mi,
            proc_idx: pi,
            pc: 0,
            vars: HashMap::new(),
            missing_params: HashSet::new(),
            with_stack: Vec::new(),
            error_handler: ErrorHandler::None,
            last_err_pc: None,
            last_err_next_pc: None,
        };
        let has_param_array = proc_decl.params.last().is_some_and(|p| p.is_param_array);
        let fixed_count = if has_param_array { proc_decl.params.len() - 1 } else { proc_decl.params.len() };
        if !has_param_array && passed.len() > proc_decl.params.len() {
            return Err(VbaError::Runtime { number: 450, message: format!("too many arguments for `{}`", proc_decl.name) });
        }
        for (idx, param) in proc_decl.params[..fixed_count].iter().enumerate() {
            let slot = match passed.get(idx) {
                Some(PassedArg { slot: Some(caller_slot), value: Some(_) }) if param.mode == PassMode::ByRef => *caller_slot,
                Some(PassedArg { value: Some(val), .. }) => self.alloc_slot(val.clone()),
                None | Some(PassedArg { value: None, .. }) if param.optional => {
                    let def = match &param.default {
                        Some(expr) => self.eval_expr(&mut temp_frame, expr)?,
                        None => {
                            if !is_scalar_declared_type(param.type_name.as_deref()) {
                                missing_params.insert(param.name.to_ascii_lowercase());
                            }
                            Variant::Empty
                        }
                    };
                    self.alloc_slot(def)
                }
                None | Some(PassedArg { value: None, .. }) => {
                    return Err(VbaError::Runtime {
                        number: 449,
                        message: format!("argument `{}` is not optional", param.name),
                    });
                }
            };
            vars.insert(param.name.to_ascii_lowercase(), slot);
        }
        if has_param_array {
            let tail_items: Vec<Variant> = passed
                .get(fixed_count..)
                .unwrap_or(&[])
                .iter()
                .map(|a| a.value.clone().unwrap_or(Variant::Empty))
                .collect();
            let slot = self.alloc_slot(Variant::Array(VbaArray::new_1d(0, tail_items)?));
            vars.insert(proc_decl.params[fixed_count].name.to_ascii_lowercase(), slot);
        }
        let ret_slot = if proc_decl.kind == ProcKind::Function {
            let slot = self.alloc_slot(Variant::Empty);
            vars.insert(proc_decl.name.to_ascii_lowercase(), slot);
            Some(slot)
        } else {
            None
        };
        let mut frame = Frame {
            module_idx: mi,
            proc_idx: pi,
            pc: 0,
            vars,
            missing_params,
            with_stack: Vec::new(),
            error_handler: ErrorHandler::None,
            last_err_pc: None,
            last_err_next_pc: None,
        };
        self.exec_frame(&mut frame)?;
        match ret_slot {
            Some(s) => {
                let raw = self.slots[s].clone();
                let val = if is_scalar_declared_type(proc_decl.return_type.as_deref()) {
                    self.resolve_default_value(raw)?
                } else {
                    raw
                };
                coerce_to_declared_type(val, proc_decl.return_type.as_deref())
            }
            None => Ok(Variant::Empty),
        }
    }

    fn exec_frame(&mut self, frame: &mut Frame) -> Result<(), VbaError> {
        let end_pc = self.program.modules[frame.module_idx].procs[frame.proc_idx].end_pc;
        while frame.pc < end_pc {
            self.instructions += 1;
            if self.instructions > self.config.max_instructions {
                return Err(VbaError::BudgetExceeded(self.config.max_instructions));
            }
            let cur_pc = frame.pc;
            let op = self.program.modules[frame.module_idx].procs[frame.proc_idx].ops[cur_pc].clone();
            frame.pc = cur_pc + 1;
            if let Err(err) = self.exec_op(frame, &op) {
                if is_fatal_error(&err) {
                    return Err(err);
                }
                self.handle_runtime_error(frame, cur_pc, cur_pc + 1, err)?;
            }
        }
        Ok(())
    }

    fn handle_runtime_error(&mut self, frame: &mut Frame, cur_pc: usize, next_pc: usize, err: VbaError) -> Result<(), VbaError> {
        self.err_number = err.err_number();
        self.err_description = err.to_string();
        match frame.error_handler {
            ErrorHandler::None => Err(err),
            ErrorHandler::ResumeNext => {
                frame.pc = next_pc;
                Ok(())
            }
            ErrorHandler::Label(target_pc) => {
                frame.last_err_pc = Some(cur_pc);
                frame.last_err_next_pc = Some(next_pc);
                frame.pc = target_pc;
                Ok(())
            }
        }
    }

    fn exec_op(&mut self, frame: &mut Frame, op: &Op) -> Result<(), VbaError> {
        match op {
            Op::Dim(d) => self.exec_dim(frame, d),
            Op::ReDim { preserve, decl } => self.exec_redim(frame, *preserve, decl),
            Op::Const(c) => {
                let val = self.eval_expr_value(frame, &c.value)?;
                let slot = self.alloc_slot(val);
                frame.vars.insert(c.name.to_ascii_lowercase(), slot);
                Ok(())
            }
            Op::Assign { target, value, is_set } => self.exec_assign(frame, target, value, *is_set),
            Op::Call { callee, args } => self.exec_call_stmt(frame, callee, args),
            Op::DebugPrint(items) => self.exec_debug_print(frame, items),
            Op::EvalToSlot { slot, expr } => {
                let val = self.eval_expr_value(frame, expr)?;
                self.set_local_slot(frame, slot, val);
                Ok(())
            }
            Op::Jump(target) => {
                frame.pc = *target;
                Ok(())
            }
            Op::JumpIfFalse { cond, target } => {
                if !self.eval_expr_value(frame, cond)?.to_bool()? {
                    frame.pc = *target;
                }
                Ok(())
            }
            Op::JumpIfCase { slot, arms, target } => {
                let lhs = self.get_var_val(frame, slot)?.unwrap_or(Variant::Empty);
                if !self.matches_case_arms(frame, &lhs, arms)? {
                    frame.pc = *target;
                }
                Ok(())
            }
            Op::ForInit { .. } | Op::ForCheck { .. } | Op::ForStep { .. } | Op::ForEachInit { .. } | Op::ForEachNext { .. } => {
                self.exec_loop_op(frame, op)
            }
            Op::PushWith(expr) => {
                let Variant::Object(handle) = self.eval_expr(frame, expr)? else {
                    return Err(VbaError::Runtime { number: 424, message: "With requires an object".into() });
                };
                frame.with_stack.push(handle);
                Ok(())
            }
            Op::PopWith => {
                frame.with_stack.pop();
                Ok(())
            }
            Op::TruncateWith(depth) => {
                frame.with_stack.truncate(*depth);
                Ok(())
            }
            Op::OnError(action) => self.exec_on_error(frame, action),
            Op::Resume(target) => self.exec_resume(frame, target),
        }
    }

    fn exec_loop_op(&mut self, frame: &mut Frame, op: &Op) -> Result<(), VbaError> {
        match op {
            Op::ForInit { var, start, end, step, end_slot, step_slot } => {
                let start_v = self.eval_expr_value(frame, start)?;
                let end_v = self.eval_expr_value(frame, end)?;
                let step_v = match step {
                    Some(s) => self.eval_expr_value(frame, s)?,
                    None => Variant::Int(1),
                };
                self.write_ident_var(frame, var, start_v)?;
                self.set_local_slot(frame, end_slot, end_v);
                self.set_local_slot(frame, step_slot, step_v);
            }
            Op::ForCheck { var, end_slot, step_slot, exit_pc } => {
                let cur = self.read_ident_var(frame, var)?.to_f64()?;
                let end = self.get_var_val(frame, end_slot)?.unwrap_or(Variant::Empty).to_f64()?;
                let step = self.get_var_val(frame, step_slot)?.unwrap_or(Variant::Int(1)).to_f64()?;
                let keep_going = if step >= 0.0 { cur <= end } else { cur >= end };
                if !keep_going {
                    frame.pc = *exit_pc;
                }
            }
            Op::ForStep { var, step_slot, head_pc } => {
                let cur = self.read_ident_var(frame, var)?;
                let step = self.get_var_val(frame, step_slot)?.unwrap_or(Variant::Int(1));
                let next = cur.add(&step)?;
                self.write_ident_var(frame, var, next)?;
                frame.pc = *head_pc;
            }
            Op::ForEachInit { iter, items_slot, idx_slot, exit_pc, .. } => {
                let val = self.eval_expr(frame, iter)?;
                let items = self.collect_for_each_items(val)?;
                if items.is_empty() {
                    frame.pc = *exit_pc;
                } else {
                    self.set_local_slot(frame, items_slot, Variant::Array(VbaArray::new_1d(0, items)?));
                    self.set_local_slot(frame, idx_slot, Variant::Int(0));
                }
            }
            Op::ForEachNext { var, items_slot, idx_slot, exit_pc } => {
                let idx = self.get_var_val(frame, idx_slot)?.unwrap_or(Variant::Int(0)).to_i64()? as usize;
                let items = self.get_var_val(frame, items_slot)?.unwrap_or(Variant::Empty);
                let Variant::Array(arr) = items else {
                    frame.pc = *exit_pc;
                    return Ok(());
                };
                if let Some(item) = arr.data.get(idx).cloned() {
                    self.write_ident_var(frame, var, item)?;
                    self.set_local_slot(frame, idx_slot, Variant::Int((idx + 1) as i64));
                } else {
                    frame.pc = *exit_pc;
                }
            }
            _ => {}
        }
        Ok(())
    }

    fn collect_for_each_items(&mut self, val: Variant) -> Result<Vec<Variant>, VbaError> {
        match val {
            Variant::Array(arr) => Ok(arr.data),
            Variant::Object(handle) => {
                if BuiltinObjects::is_builtin(handle) {
                    return self.builtins.iter_items(handle);
                }
                let v = self.host.get_property(handle, "Value", &[])?;
                match v {
                    Variant::Array(arr) => Ok(arr.data),
                    other => Ok(vec![other]),
                }
            }
            _ => Err(VbaError::Runtime { number: 13, message: "For Each requires an array or collection".into() }),
        }
    }

    fn exec_dim(&mut self, frame: &mut Frame, decl: &VarDecl) -> Result<(), VbaError> {
        let base = self.program.modules[frame.module_idx].option_base;
        let val = self.default_var_value(decl, base, Some(frame))?;
        let slot = self.alloc_slot(val);
        frame.vars.insert(decl.name.to_ascii_lowercase(), slot);
        Ok(())
    }

    fn exec_redim(&mut self, frame: &mut Frame, preserve: bool, decl: &VarDecl) -> Result<(), VbaError> {
        let base = self.program.modules[frame.module_idx].option_base;
        let Some(bounds_exprs) = &decl.bounds else {
            return Err(VbaError::Runtime { number: 9, message: "ReDim requires dimensions".into() });
        };
        let bounds = self.eval_bounds(bounds_exprs, base, Some(frame))?;
        let mut next = VbaArray::filled(bounds)?;
        if preserve
            && let Some(slot) = self.find_slot(frame, &decl.name)
            && let Variant::Array(old) = &self.slots[slot]
        {
            let copy_len = old.data.len().min(next.data.len());
            next.data[..copy_len].clone_from_slice(&old.data[..copy_len]);
        }
        self.write_ident_var(frame, &decl.name, Variant::Array(next))
    }

    fn default_var_value(&mut self, decl: &VarDecl, option_base: i64, frame: Option<&mut Frame>) -> Result<Variant, VbaError> {
        if let Some(bounds_exprs) = &decl.bounds {
            let bounds = self.eval_bounds(bounds_exprs, option_base, frame)?;
            return Ok(Variant::Array(VbaArray::filled(bounds)?));
        }
        if decl.is_dynamic_array {
            return Ok(Variant::Empty);
        }
        if decl.is_new {
            let class_name = decl.type_name.as_deref().unwrap_or_default();
            return self.instantiate_class(class_name);
        }
        if let Some(ty) = decl.type_name.as_deref()
            && self.is_enum_type(ty)
        {
            return Ok(Variant::Int(0));
        }
        Ok(match decl.type_name.as_deref().map(str::to_ascii_lowercase).as_deref() {
            Some("integer" | "long" | "longlong" | "byte") => Variant::Int(0),
            Some("double" | "single" | "currency") => Variant::Double(0.0),
            Some("boolean") => Variant::Bool(false),
            Some("string") => Variant::String(String::new()),
            Some("date") => Variant::Date(0.0),
            Some(
                "object"
                | "collection"
                | "vba.collection"
                | "dictionary"
                | "scripting.dictionary"
                | "regexp"
                | "vbscript.regexp"
                | "range"
                | "worksheet"
                | "workbook"
                | "application",
            ) => Variant::Object(ObjectHandle::NOTHING),
            _ => Variant::Empty,
        })
    }

    fn eval_bounds(&mut self, exprs: &[(Option<Expr>, Expr)], base: i64, mut frame: Option<&mut Frame>) -> Result<Vec<(i64, i64)>, VbaError> {
        let mut out = Vec::with_capacity(exprs.len());
        for (lo_expr, hi_expr) in exprs {
            let lo = match (lo_expr, frame.as_deref_mut()) {
                (Some(e), Some(f)) => self.eval_expr_value(f, e)?.to_i64()?,
                (Some(e), None) => self.eval_const_expr(0, e)?.to_i64()?,
                (None, _) => base,
            };
            let hi = match frame.as_deref_mut() {
                Some(f) => self.eval_expr_value(f, hi_expr)?.to_i64()?,
                None => self.eval_const_expr(0, hi_expr)?.to_i64()?,
            };
            out.push((lo, hi));
        }
        Ok(out)
    }

    fn exec_on_error(&self, frame: &mut Frame, action: &ErrorAction) -> Result<(), VbaError> {
        frame.error_handler = match action {
            ErrorAction::ResumeNext => ErrorHandler::ResumeNext,
            ErrorAction::Reset => ErrorHandler::None,
            ErrorAction::GoToLabel(label) => {
                let pc = *self.program.modules[frame.module_idx].procs[frame.proc_idx]
                    .labels
                    .get(&label.to_ascii_lowercase())
                    .ok_or_else(|| VbaError::Runtime { number: 1004, message: format!("error label `{label}` not found") })?;
                ErrorHandler::Label(pc)
            }
        };
        Ok(())
    }

    fn exec_resume(&mut self, frame: &mut Frame, target: &ResumeTarget) -> Result<(), VbaError> {
        self.err_number = 0;
        self.err_description.clear();
        let next_pc = match target {
            ResumeTarget::Retry => frame.last_err_pc.ok_or_else(|| VbaError::Runtime { number: 20, message: "Resume without error".into() })?,
            ResumeTarget::Next => frame.last_err_next_pc.ok_or_else(|| VbaError::Runtime { number: 20, message: "Resume without error".into() })?,
            ResumeTarget::Label(label) => *self.program.modules[frame.module_idx].procs[frame.proc_idx]
                .labels
                .get(&label.to_ascii_lowercase())
                .ok_or_else(|| VbaError::Runtime { number: 1004, message: format!("label `{label}` not found") })?,
        };
        frame.pc = next_pc;
        Ok(())
    }

    fn matches_case_arms(&mut self, frame: &mut Frame, lhs: &Variant, arms: &[CaseArm]) -> Result<bool, VbaError> {
        for arm in arms {
            let matched = match arm {
                CaseArm::Value(e) => {
                    let rhs = self.eval_expr_value(frame, e)?;
                    matches!(lhs.compare_op(CmpOp::Eq, &rhs)?, Variant::Bool(true))
                }
                CaseArm::Range(lo_e, hi_e) => {
                    let lo = self.eval_expr_value(frame, lo_e)?;
                    let hi = self.eval_expr_value(frame, hi_e)?;
                    matches!(lhs.compare_op(CmpOp::Ge, &lo)?, Variant::Bool(true))
                        && matches!(lhs.compare_op(CmpOp::Le, &hi)?, Variant::Bool(true))
                }
                CaseArm::Is(op, e) => {
                    let rhs = self.eval_expr_value(frame, e)?;
                    matches!(lhs.compare_op(*op, &rhs)?, Variant::Bool(true))
                }
            };
            if matched {
                return Ok(true);
            }
        }
        Ok(false)
    }

    fn resolve_default_value(&mut self, val: Variant) -> Result<Variant, VbaError> {
        match val {
            Variant::Object(handle) if handle != ObjectHandle::NOTHING => {
                if BuiltinObjects::is_builtin(handle) {
                    self.builtins.default_value(handle)
                } else {
                    self.host.get_property(handle, "Value", &[])
                }
            }
            other => Ok(other),
        }
    }

    fn eval_expr_value(&mut self, frame: &mut Frame, expr: &Expr) -> Result<Variant, VbaError> {
        let v = self.eval_expr(frame, expr)?;
        self.resolve_default_value(v)
    }

    fn check_blocked_api(&self, name: &str) -> Result<(), VbaError> {
        match name.to_ascii_lowercase().as_str() {
            "shell" if !self.config.policy.allow_shell => {
                Err(VbaError::SecurityBlocked("Shell execution is blocked by VBA sandbox policy".into()))
            }
            "kill" | "filecopy" | "rmdir" | "mkdir" | "open" | "chdir" | "chdrive" | "setattr"
                if !self.config.policy.allow_file_io =>
            {
                Err(VbaError::SecurityBlocked(format!("filesystem API `{name}` is blocked by VBA sandbox policy")))
            }
            "getobject" if !self.config.policy.allow_unsafe_com => {
                Err(VbaError::SecurityBlocked("GetObject is blocked by VBA sandbox policy".into()))
            }
            _ => Ok(()),
        }
    }

    fn create_object(&mut self, prog_id: &str) -> Result<Variant, VbaError> {
        match prog_id.trim().to_ascii_lowercase().as_str() {
            "scripting.dictionary" => Ok(Variant::Object(self.builtins.new_dictionary())),
            "vbscript.regexp" => Ok(Variant::Object(self.builtins.new_regexp())),
            _ => {
                if !self.config.policy.allow_unsafe_com {
                    return Err(VbaError::SecurityBlocked(format!(
                        "CreateObject(\"{prog_id}\") is blocked by VBA sandbox policy"
                    )));
                }
                Err(VbaError::HostUnsupported(format!("CreateObject(\"{prog_id}\") is not supported")))
            }
        }
    }

    fn instantiate_class(&mut self, class_name: &str) -> Result<Variant, VbaError> {
        match class_name.trim().to_ascii_lowercase().as_str() {
            "collection" | "vba.collection" => Ok(Variant::Object(self.builtins.new_collection())),
            "scripting.dictionary" | "dictionary" => Ok(Variant::Object(self.builtins.new_dictionary())),
            "vbscript.regexp" | "regexp" => Ok(Variant::Object(self.builtins.new_regexp())),
            _ => {
                if !self.config.policy.allow_unsafe_com {
                    return Err(VbaError::SecurityBlocked(format!("New {class_name} is blocked by VBA sandbox policy")));
                }
                Err(VbaError::Runtime { number: 429, message: format!("cannot instantiate `{class_name}`") })
            }
        }
    }

    fn exec_debug_print(&mut self, frame: &mut Frame, items: &[PrintItem]) -> Result<(), VbaError> {
        let mut out = String::new();
        for item in items {
            if let Some(expr) = &item.expr {
                let val = self.eval_expr_value(frame, expr)?;
                let text = match val {
                    Variant::Null => "Null".to_string(),
                    other => other.to_vba_string()?,
                };
                out.push_str(&text);
            }
            if item.sep == PrintSep::Comma {
                out.push('\t');
            }
        }
        self.host.debug_print(&out);
        Ok(())
    }

    fn exec_assign(&mut self, frame: &mut Frame, target: &Expr, value_expr: &Expr, is_set: bool) -> Result<(), VbaError> {
        let raw_value = self.eval_expr(frame, value_expr)?;
        let value = if is_set {
            if !matches!(raw_value, Variant::Object(_)) {
                return Err(VbaError::Runtime { number: 424, message: "Object required in Set assignment".into() });
            }
            raw_value
        } else {
            self.resolve_default_value(raw_value)?
        };
        match target {
            Expr::Ident(name) => {
                if !is_set {
                    if let Some(slot) = self.find_slot(frame, name) {
                        if let Variant::Object(handle) = self.slots[slot]
                            && handle != ObjectHandle::NOTHING
                            && !BuiltinObjects::is_builtin(handle)
                        {
                            return self.host.set_property(handle, "Value", &[], value);
                        }
                    } else if (name.eq_ignore_ascii_case("activecell") || name.eq_ignore_ascii_case("selection"))
                        && let Some(handle) = self.try_root_object(frame, name)?
                        && handle != ObjectHandle::NOTHING
                    {
                        return self.host.set_property(handle, "Value", &[], value);
                    }
                }
                self.write_ident_var(frame, name, value)
            }
            Expr::WithMember(member) => {
                let obj = frame.with_stack.last().copied().ok_or_else(|| VbaError::Runtime { number: 424, message: "missing With object".into() })?;
                self.set_member_on(obj, member, &[], value, is_set)
            }
            Expr::Member { object, member } => {
                let Variant::Object(obj) = self.eval_expr(frame, object)? else {
                    return Err(VbaError::Runtime { number: 424, message: "object required".into() });
                };
                self.set_member_on(obj, member, &[], value, is_set)
            }
            Expr::CallOrIndex { callee, args } => self.exec_indexed_assign(frame, callee, args, value, is_set),
            _ => Err(VbaError::Runtime { number: 424, message: "invalid assignment target".into() }),
        }
    }

    fn set_member_on(&mut self, obj: ObjectHandle, member: &str, args: &[Variant], value: Variant, is_set: bool) -> Result<(), VbaError> {
        if BuiltinObjects::is_builtin(obj) {
            return self.builtins.set_property(obj, member, args, value);
        }
        if !is_set && !args.is_empty() && (member.eq_ignore_ascii_case("range") || member.eq_ignore_ascii_case("cells")) {
            let sub = self.eval_host_member_on(obj, member, args)?;
            if let Variant::Object(sub_obj) = sub {
                return self.host.set_property(sub_obj, "Value", &[], value);
            }
            return Err(VbaError::Runtime { number: 424, message: "object required".into() });
        }
        match self.host.set_property(obj, member, args, value.clone()) {
            Ok(()) => Ok(()),
            Err(VbaError::HostUnsupported(msg)) if !is_set => {
                if let Ok(Variant::Object(sub_obj)) = self.eval_host_member_on(obj, member, args)
                    && sub_obj != ObjectHandle::NOTHING
                {
                    return self.host.set_property(sub_obj, "Value", &[], value);
                }
                Err(VbaError::HostUnsupported(msg))
            }
            Err(e) => Err(e),
        }
    }

    fn exec_indexed_assign(&mut self, frame: &mut Frame, callee: &Expr, args: &[CallArg], value: Variant, is_set: bool) -> Result<(), VbaError> {
        let arg_vals = self.eval_arg_values(frame, args)?;
        if let Expr::Ident(name) = callee
            && let Some(slot) = self.find_slot(frame, name)
        {
            if matches!(self.slots[slot], Variant::Array(_)) {
                let indices = self.eval_array_indices(&arg_vals)?;
                if let Variant::Array(arr) = &mut self.slots[slot] {
                    *arr.get_mut(&indices)? = value;
                }
                return Ok(());
            }
            if let Variant::Object(obj) = self.slots[slot] {
                if BuiltinObjects::is_builtin(obj) {
                    let resolved_args = self.resolve_variant_slice(&arg_vals)?;
                    return self.builtins.set_default_indexed(obj, &resolved_args, value);
                }
                return self.set_member_on(obj, "Item", &arg_vals, value, is_set);
            }
        }
        if let Expr::Member { object, member } = callee {
            let Variant::Object(obj) = self.eval_expr(frame, object)? else {
                return Err(VbaError::Runtime { number: 424, message: "object required".into() });
            };
            let resolved = if BuiltinObjects::is_builtin(obj) { self.resolve_variant_slice(&arg_vals)? } else { arg_vals };
            return self.set_member_on(obj, member, &resolved, value, is_set);
        }
        if let Expr::WithMember(member) = callee {
            let obj = frame.with_stack.last().copied().ok_or_else(|| VbaError::Runtime { number: 424, message: "missing With object".into() })?;
            let resolved = if BuiltinObjects::is_builtin(obj) { self.resolve_variant_slice(&arg_vals)? } else { arg_vals };
            return self.set_member_on(obj, member, &resolved, value, is_set);
        }
        if !is_set
            && let Variant::Object(obj) = self.eval_call_or_index(frame, callee, args)?
            && obj != ObjectHandle::NOTHING
            && !BuiltinObjects::is_builtin(obj)
        {
            return self.host.set_property(obj, "Value", &[], value);
        }
        Err(VbaError::Runtime { number: 13, message: "cannot assign to indexed expression".into() })
    }

    fn exec_call_stmt(&mut self, frame: &mut Frame, callee: &Expr, args: &[CallArg]) -> Result<(), VbaError> {
        match callee {
            Expr::Ident(name) => self.exec_ident_call_stmt(frame, name, args),
            Expr::Member { object, member } => self.exec_member_call(frame, object, member, args),
            Expr::WithMember(member) => {
                let obj = frame.with_stack.last().copied().ok_or_else(|| VbaError::Runtime { number: 424, message: "missing With object".into() })?;
                self.exec_object_method(frame, obj, member, args)
            }
            _ => Err(VbaError::Runtime { number: 438, message: "invalid procedure call".into() }),
        }
    }

    fn exec_ident_call_stmt(&mut self, frame: &mut Frame, name: &str, args: &[CallArg]) -> Result<(), VbaError> {
        self.check_blocked_api(name)?;
        let lower = name.to_ascii_lowercase();
        if lower == "doevents" {
            if !args.is_empty() {
                return Err(VbaError::Runtime { number: 450, message: "wrong number of arguments for `DoEvents`".into() });
            }
            return Ok(());
        }
        if lower == "randomize" {
            return self.exec_randomize(frame, args);
        }
        if lower == "msgbox" {
            let _ = self.call_msgbox(frame, args)?;
            return Ok(());
        }
        if lower == "createobject" {
            let _ = self.call_create_object(frame, args)?;
            return Ok(());
        }
        if let Some((mi, pi)) = self.program.resolve_proc(Some(frame.module_idx), name) {
            let passed = self.prepare_proc_args(frame, mi, pi, args)?;
            let _ = self.invoke_proc(mi, pi, passed)?;
            return Ok(());
        }
        if is_stdlib(name) {
            let vals = self.eval_stdlib_args(frame, name, args)?;
            let _ = call_stdlib(name, &vals)?;
            return Ok(());
        }
        Err(VbaError::ProcNotFound(name.to_string()))
    }

    fn exec_randomize(&mut self, frame: &mut Frame, args: &[CallArg]) -> Result<(), VbaError> {
        if args.len() > 1 {
            return Err(VbaError::Runtime { number: 450, message: "wrong number of arguments for `Randomize`".into() });
        }
        let seed_bits: u64 = if let Some(arg) = args.first()
            && let Some(expr) = &arg.value
        {
            self.eval_expr_value(frame, expr)?.to_f64()?.to_bits()
        } else {
            self.default_randomize_entropy()
        };
        let mixed = ((seed_bits ^ (seed_bits >> 24) ^ (seed_bits >> 40)) as u32) & 0x00FF_FFFF;
        self.rng_seed = (self.rng_seed ^ mixed) & 0x00FF_FFFF;
        Ok(())
    }

    fn default_randomize_entropy(&self) -> u64 {
        #[cfg(not(target_arch = "wasm32"))]
        {
            let now = chrono::Local::now();
            (now.timestamp_millis() as u64) ^ u64::from(now.timestamp_subsec_nanos()) ^ self.instructions
        }
        #[cfg(target_arch = "wasm32")]
        {
            self.instructions.wrapping_mul(6_364_136_223_846_793_005).wrapping_add(1)
        }
    }

    fn next_rnd(&mut self, arg: Option<f64>) -> f64 {
        match arg {
            Some(0.0) => self.last_rnd,
            Some(n) if n < 0.0 => {
                let bits = n.to_bits();
                let seed = ((bits ^ (bits >> 24) ^ (bits >> 40)) as u32) & 0x00FF_FFFF;
                self.rng_seed = seed.wrapping_mul(1_140_671_485).wrapping_add(12_820_163) & 0x00FF_FFFF;
                self.last_rnd = f64::from(self.rng_seed) / 16_777_216.0;
                self.last_rnd
            }
            _ => {
                self.rng_seed = self.rng_seed.wrapping_mul(1_140_671_485).wrapping_add(12_820_163) & 0x00FF_FFFF;
                self.last_rnd = f64::from(self.rng_seed) / 16_777_216.0;
                self.last_rnd
            }
        }
    }

    fn eval_rnd_call(&mut self, frame: &mut Frame, args: &[CallArg]) -> Result<Variant, VbaError> {
        if args.len() > 1 {
            return Err(VbaError::Runtime { number: 450, message: "wrong number of arguments for `Rnd`".into() });
        }
        let arg = if let Some(first) = args.first()
            && let Some(expr) = &first.value
        {
            Some(self.eval_expr_value(frame, expr)?.to_f64()?)
        } else {
            None
        };
        Ok(Variant::Double(self.next_rnd(arg)))
    }

    fn eval_is_missing(&mut self, frame: &mut Frame, args: &[CallArg]) -> Result<Variant, VbaError> {
        if args.len() != 1 {
            return Err(VbaError::Runtime { number: 450, message: "wrong number of arguments for `IsMissing`".into() });
        }
        if let Some(Expr::Ident(var_name)) = args[0].value.as_ref() {
            return Ok(Variant::Bool(frame.missing_params.contains(&var_name.to_ascii_lowercase())));
        }
        if let Some(expr) = &args[0].value {
            let _ = self.eval_expr(frame, expr)?;
        }
        Ok(Variant::Bool(false))
    }

    fn exec_member_call(&mut self, frame: &mut Frame, object: &Expr, member: &str, args: &[CallArg]) -> Result<(), VbaError> {
        if let Expr::Ident(root) = object {
            if root.eq_ignore_ascii_case("err") {
                return self.exec_err_method(frame, member, args);
            }
            if is_vba_namespace(root) && self.find_slot(frame, root).is_none() {
                self.check_blocked_api(member)?;
                if member.eq_ignore_ascii_case("createobject") {
                    let _ = self.call_create_object(frame, args)?;
                    return Ok(());
                }
                if member.eq_ignore_ascii_case("doevents") {
                    return Ok(());
                }
                if member.eq_ignore_ascii_case("randomize") {
                    return self.exec_randomize(frame, args);
                }
            }
            if self.find_slot(frame, root).is_none()
                && let Some((mi, pi)) = self.program.find_module_proc(root, member)
            {
                let passed = self.prepare_proc_args(frame, mi, pi, args)?;
                let _ = self.invoke_proc(mi, pi, passed)?;
                return Ok(());
            }
        }
        let Variant::Object(obj) = self.eval_expr(frame, object)? else {
            return Err(VbaError::Runtime { number: 424, message: "object required".into() });
        };
        self.exec_object_method(frame, obj, member, args)
    }

    fn exec_object_method(&mut self, frame: &mut Frame, obj: ObjectHandle, member: &str, args: &[CallArg]) -> Result<(), VbaError> {
        if BuiltinObjects::is_builtin(obj) {
            let named_args = self.eval_builtin_args(frame, obj, member, args)?;
            let _ = self.builtins.get_or_call(obj, member, &named_args)?;
            return Ok(());
        }
        let vals = self.eval_arg_values(frame, args)?;
        let _ = self.host.call_method(obj, member, &vals)?;
        Ok(())
    }

    fn exec_err_method(&mut self, frame: &mut Frame, member: &str, args: &[CallArg]) -> Result<(), VbaError> {
        match member.to_ascii_lowercase().as_str() {
            "clear" => {
                self.err_number = 0;
                self.err_description.clear();
                Ok(())
            }
            "raise" => {
                let vals = self.eval_arg_values_opt_resolved(frame, args)?;
                let number = vals.first().and_then(Option::as_ref).map(Variant::to_i64).transpose()?.unwrap_or(5);
                let num_u32 = u32::try_from(number).unwrap_or(5);
                let desc = vals.get(2).and_then(Option::as_ref).map(Variant::to_vba_string).transpose()?.unwrap_or_else(|| format!("Error {num_u32}"));
                Err(VbaError::Runtime { number: num_u32, message: desc })
            }
            _ => Err(VbaError::Runtime { number: 438, message: format!("Err.{member} not supported") }),
        }
    }

    fn eval_expr(&mut self, frame: &mut Frame, expr: &Expr) -> Result<Variant, VbaError> {
        match expr {
            Expr::Empty => Ok(Variant::Empty),
            Expr::Null => Ok(Variant::Null),
            Expr::Nothing => Ok(Variant::Object(ObjectHandle::NOTHING)),
            Expr::Bool(b) => Ok(Variant::Bool(*b)),
            Expr::Int(i) => Ok(Variant::Int(*i)),
            Expr::Double(d) => Ok(Variant::Double(*d)),
            Expr::Str(s) => Ok(Variant::String(s.clone())),
            Expr::Date(d) => Ok(Variant::Date(*d)),
            Expr::New(class_name) => self.instantiate_class(class_name),
            Expr::Paren(inner) => self.eval_expr(frame, inner),
            Expr::Ident(name) => self.eval_ident(frame, name),
            Expr::WithMember(member) => {
                let obj = frame.with_stack.last().copied().ok_or_else(|| VbaError::Runtime { number: 424, message: "missing With object".into() })?;
                self.eval_member_on(frame, obj, member, &[])
            }
            Expr::Member { object, member } => self.eval_member_expr(frame, object, member, &[]),
            Expr::CallOrIndex { callee, args } => self.eval_call_or_index(frame, callee, args),
            Expr::Unary { op, expr } => {
                let v = self.eval_expr_value(frame, expr)?;
                match op {
                    UnaryOp::Neg => v.negate(),
                    UnaryOp::Pos => Ok(Variant::Double(v.to_f64()?)),
                    UnaryOp::Not => v.bit_not(),
                }
            }
            Expr::Binary { op, lhs, rhs } => {
                if *op == BinaryOp::Is {
                    let l = self.eval_expr(frame, lhs)?;
                    let r = self.eval_expr(frame, rhs)?;
                    return eval_binary(*op, &l, &r);
                }
                let l = self.eval_expr_value(frame, lhs)?;
                let r = self.eval_expr_value(frame, rhs)?;
                eval_binary(*op, &l, &r)
            }
        }
    }

    fn eval_ident(&mut self, frame: &mut Frame, name: &str) -> Result<Variant, VbaError> {
        if let Some(slot) = self.find_slot(frame, name) {
            return Ok(self.slots[slot].clone());
        }
        if let Some(c) = lookup_constant(name) {
            return Ok(c);
        }
        if let Some(obj) = self.try_root_object(frame, name)? {
            return Ok(Variant::Object(obj));
        }
        if let Some(v) = self.try_zero_arg_builtin(name)? {
            return Ok(v);
        }
        if let Some((mi, pi)) = self.program.resolve_proc(Some(frame.module_idx), name)
            && self.program.modules[mi].procs[pi].decl.kind == ProcKind::Function
        {
            return self.invoke_proc(mi, pi, Vec::new());
        }
        if self.program.modules[frame.module_idx].option_explicit {
            return Err(VbaError::Runtime { number: 500, message: format!("variable `{name}` not defined (Option Explicit)") });
        }
        let slot = self.alloc_slot(Variant::Empty);
        frame.vars.insert(name.to_ascii_lowercase(), slot);
        Ok(Variant::Empty)
    }

    fn try_zero_arg_builtin(&mut self, name: &str) -> Result<Option<Variant>, VbaError> {
        match name.to_ascii_lowercase().as_str() {
            "now" | "date" | "time" => call_stdlib(name, &[]),
            "rnd" => Ok(Some(Variant::Double(self.next_rnd(None)))),
            "doevents" => Ok(Some(Variant::Int(0))),
            _ => Ok(None),
        }
    }

    fn try_root_object(&mut self, frame: &Frame, name: &str) -> Result<Option<ObjectHandle>, VbaError> {
        match name.to_ascii_lowercase().as_str() {
            "application" => self.host.application().map(Some),
            "thisworkbook" | "activeworkbook" => self.host.active_workbook().map(Some),
            "activesheet" => self.host.active_sheet().map(Some),
            "me" => self.resolve_me_object(frame),
            "worksheets" | "sheets" => self.try_root_collection_prop(name),
            "workbooks" => self.try_root_app_prop("Workbooks"),
            "activecell" => self.try_root_app_prop("ActiveCell"),
            "selection" => self.try_root_app_prop("Selection"),
            "worksheetfunction" => self.try_root_app_prop("WorksheetFunction"),
            "cells" => match self.host.cells(None, None, None) {
                Ok(h) => Ok(Some(h)),
                Err(VbaError::HostUnsupported(_)) => Ok(None),
                Err(e) => Err(e),
            },
            "rows" | "columns" => self.try_root_sheet_prop(name),
            _ => Ok(None),
        }
    }

    fn resolve_me_object(&mut self, frame: &Frame) -> Result<Option<ObjectHandle>, VbaError> {
        let mod_name = &self.program.modules[frame.module_idx].name;
        if mod_name.eq_ignore_ascii_case("thisworkbook") {
            return self.host.active_workbook().map(Some);
        }
        if self.program.modules[frame.module_idx].kind == ModuleKind::Document {
            if let Ok(h) = self.host.worksheet(None, &Variant::String(mod_name.clone())) {
                return Ok(Some(h));
            }
            return self.host.active_sheet().map(Some);
        }
        Ok(None)
    }

    fn try_root_collection_prop(&mut self, name: &str) -> Result<Option<ObjectHandle>, VbaError> {
        let wb = match self.host.active_workbook() {
            Ok(h) => h,
            Err(VbaError::HostUnsupported(_)) => return Ok(None),
            Err(e) => return Err(e),
        };
        match self.host.get_property(wb, name, &[]) {
            Ok(Variant::Object(h)) => Ok(Some(h)),
            Ok(_) | Err(VbaError::HostUnsupported(_)) => Ok(None),
            Err(e) => Err(e),
        }
    }

    fn try_root_app_prop(&mut self, name: &str) -> Result<Option<ObjectHandle>, VbaError> {
        let app = match self.host.application() {
            Ok(h) => h,
            Err(VbaError::HostUnsupported(_)) => return Ok(None),
            Err(e) => return Err(e),
        };
        match self.host.get_property(app, name, &[]) {
            Ok(Variant::Object(h)) => Ok(Some(h)),
            Ok(_) | Err(VbaError::HostUnsupported(_)) => Ok(None),
            Err(e) => Err(e),
        }
    }

    fn try_root_sheet_prop(&mut self, name: &str) -> Result<Option<ObjectHandle>, VbaError> {
        let sh = match self.host.active_sheet() {
            Ok(h) => h,
            Err(VbaError::HostUnsupported(_)) => return Ok(None),
            Err(e) => return Err(e),
        };
        match self.host.get_property(sh, name, &[]) {
            Ok(Variant::Object(h)) => Ok(Some(h)),
            Ok(_) | Err(VbaError::HostUnsupported(_)) => Ok(None),
            Err(e) => Err(e),
        }
    }

    fn eval_member_expr(&mut self, frame: &mut Frame, object: &Expr, member: &str, args: &[CallArg]) -> Result<Variant, VbaError> {
        if let Expr::Ident(root) = object {
            if root.eq_ignore_ascii_case("err") {
                return self.eval_err_member(member);
            }
            if self.find_slot(frame, root).is_none() {
                if args.is_empty()
                    && let Some(val) = self.lookup_enum_member(frame.module_idx, root, member)
                {
                    return Ok(Variant::Int(val));
                }
                if is_vba_namespace(root)
                    && let Some(res) = self.eval_vba_namespace_member(frame, member, args)?
                {
                    return Ok(res);
                }
                if let Some((mi, pi)) = self.program.find_module_proc(root, member) {
                    let passed = self.prepare_proc_args(frame, mi, pi, args)?;
                    return self.invoke_proc(mi, pi, passed);
                }
            }
        }
        let Variant::Object(obj) = self.eval_expr(frame, object)? else {
            return Err(VbaError::Runtime { number: 424, message: "object required".into() });
        };
        self.eval_member_on(frame, obj, member, args)
    }

    fn eval_vba_namespace_member(&mut self, frame: &mut Frame, member: &str, args: &[CallArg]) -> Result<Option<Variant>, VbaError> {
        self.check_blocked_api(member)?;
        if member.eq_ignore_ascii_case("createobject") {
            return self.call_create_object(frame, args).map(Some);
        }
        if member.eq_ignore_ascii_case("rnd") {
            return self.eval_rnd_call(frame, args).map(Some);
        }
        if member.eq_ignore_ascii_case("ismissing") {
            return self.eval_is_missing(frame, args).map(Some);
        }
        if args.is_empty()
            && let Some(c) = lookup_constant(member)
        {
            return Ok(Some(c));
        }
        if is_stdlib(member) {
            let vals = self.eval_stdlib_args(frame, member, args)?;
            return call_stdlib(member, &vals);
        }
        Ok(None)
    }

    fn eval_err_member(&mut self, member: &str) -> Result<Variant, VbaError> {
        match member.to_ascii_lowercase().as_str() {
            "number" => Ok(Variant::Int(i64::from(self.err_number))),
            "description" => Ok(Variant::String(self.err_description.clone())),
            "clear" => {
                self.err_number = 0;
                self.err_description.clear();
                Ok(Variant::Empty)
            }
            _ => Err(VbaError::Runtime { number: 438, message: format!("Err.{member} not supported") }),
        }
    }

    fn eval_member_on(&mut self, frame: &mut Frame, obj: ObjectHandle, member: &str, args: &[CallArg]) -> Result<Variant, VbaError> {
        if BuiltinObjects::is_builtin(obj) {
            let named_args = self.eval_builtin_args(frame, obj, member, args)?;
            return self.builtins.get_or_call(obj, member, &named_args);
        }
        let vals = self.eval_arg_values(frame, args)?;
        self.eval_host_member_on(obj, member, &vals)
    }

    fn eval_host_member_on(&mut self, obj: ObjectHandle, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
        match member.to_ascii_lowercase().as_str() {
            "range" if !args.is_empty() && args.len() <= 2 => match self.host.range(Some(obj), &args[0], args.get(1)) {
                Ok(h) => Ok(Variant::Object(h)),
                Err(VbaError::HostUnsupported(_)) => self.host.get_property(obj, member, args),
                Err(e) => Err(e),
            },
            "cells" => {
                let resolved = self.resolve_variant_slice(args)?;
                match self.host.cells(Some(obj), resolved.first(), resolved.get(1)) {
                    Ok(h) => Ok(Variant::Object(h)),
                    Err(VbaError::HostUnsupported(_)) => self.host.get_property(obj, member, &resolved),
                    Err(e) => Err(e),
                }
            }
            "worksheets" | "sheets" if args.len() == 1 => {
                let key = self.resolve_default_value(args[0].clone())?;
                match self.host.worksheet(Some(obj), &key) {
                    Ok(h) => Ok(Variant::Object(h)),
                    Err(VbaError::HostUnsupported(_)) => self.host.get_property(obj, member, &[key]),
                    Err(e) => Err(e),
                }
            }
            "workbooks" if args.len() == 1 => {
                let key = self.resolve_default_value(args[0].clone())?;
                match self.host.workbook(&key) {
                    Ok(h) => Ok(Variant::Object(h)),
                    Err(VbaError::HostUnsupported(_)) => self.host.get_property(obj, member, &[key]),
                    Err(e) => Err(e),
                }
            }
            "offset" | "resize" | "end" | "rows" | "columns" if !args.is_empty() => {
                let resolved = self.resolve_variant_slice(args)?;
                match self.host.get_property(obj, member, &resolved) {
                    Ok(v) => Ok(v),
                    Err(VbaError::HostUnsupported(_)) => self.host.call_method(obj, member, &resolved),
                    Err(e) => Err(e),
                }
            }
            _ => match self.host.get_property(obj, member, args) {
                Ok(v) => Ok(v),
                Err(VbaError::HostUnsupported(_)) => self.host.call_method(obj, member, args),
                Err(e) => Err(e),
            },
        }
    }

    fn eval_call_or_index(&mut self, frame: &mut Frame, callee: &Expr, args: &[CallArg]) -> Result<Variant, VbaError> {
        match callee {
            Expr::Ident(name) => self.eval_ident_call_or_index(frame, name, args),
            Expr::Member { object, member } => self.eval_member_expr(frame, object, member, args),
            Expr::WithMember(member) => {
                let obj = frame.with_stack.last().copied().ok_or_else(|| VbaError::Runtime { number: 424, message: "missing With object".into() })?;
                self.eval_member_on(frame, obj, member, args)
            }
            other => {
                let base = self.eval_expr(frame, other)?;
                let vals = self.eval_arg_values(frame, args)?;
                self.index_value(base, &vals)
            }
        }
    }

    fn index_value(&mut self, base: Variant, vals: &[Variant]) -> Result<Variant, VbaError> {
        match base {
            Variant::Array(arr) => {
                let indices = self.eval_array_indices(vals)?;
                arr.get(&indices).cloned()
            }
            Variant::Object(obj) => {
                if BuiltinObjects::is_builtin(obj) {
                    let resolved = self.resolve_variant_slice(vals)?;
                    return self.builtins.get_default_indexed(obj, &resolved);
                }
                self.host.get_property(obj, "Item", vals)
            }
            _ => Err(VbaError::Runtime { number: 13, message: "expression is not callable or indexable".into() }),
        }
    }

    fn eval_ident_call_or_index(&mut self, frame: &mut Frame, name: &str, args: &[CallArg]) -> Result<Variant, VbaError> {
        if let Some(slot) = self.find_slot(frame, name) {
            match self.slots[slot] {
                Variant::Array(_) => {
                    let vals = self.eval_arg_values(frame, args)?;
                    let indices = self.eval_array_indices(&vals)?;
                    let Variant::Array(arr) = &self.slots[slot] else {
                        return Err(VbaError::Runtime { number: 13, message: "expected array".into() });
                    };
                    return arr.get(&indices).cloned();
                }
                Variant::Object(obj) => {
                    let vals = self.eval_arg_values(frame, args)?;
                    return self.index_value(Variant::Object(obj), &vals);
                }
                _ => {}
            }
        }
        self.check_blocked_api(name)?;
        if name.eq_ignore_ascii_case("doevents") {
            if !args.is_empty() {
                return Err(VbaError::Runtime { number: 450, message: "wrong number of arguments for `DoEvents`".into() });
            }
            return Ok(Variant::Int(0));
        }
        if name.eq_ignore_ascii_case("ismissing") {
            return self.eval_is_missing(frame, args);
        }
        if name.eq_ignore_ascii_case("rnd") {
            return self.eval_rnd_call(frame, args);
        }
        if name.eq_ignore_ascii_case("createobject") {
            return self.call_create_object(frame, args);
        }
        if is_stdlib(name) {
            let vals = self.eval_stdlib_args(frame, name, args)?;
            if let Some(v) = call_stdlib(name, &vals)? {
                return Ok(v);
            }
        }
        if let Some(res) = self.try_host_root_call(frame, name, args)? {
            return Ok(res);
        }
        if let Some((mi, pi)) = self.program.resolve_proc(Some(frame.module_idx), name) {
            let passed = self.prepare_proc_args(frame, mi, pi, args)?;
            return self.invoke_proc(mi, pi, passed);
        }
        Err(VbaError::ProcNotFound(name.to_string()))
    }

    fn call_create_object(&mut self, frame: &mut Frame, args: &[CallArg]) -> Result<Variant, VbaError> {
        let vals = self.eval_arg_values_opt_resolved(frame, args)?;
        let prog_id = vals
            .first()
            .and_then(Option::as_ref)
            .ok_or_else(|| VbaError::Runtime { number: 450, message: "CreateObject requires ProgID argument".into() })?
            .to_vba_string()?;
        self.create_object(&prog_id)
    }

    fn call_msgbox(&mut self, frame: &mut Frame, args: &[CallArg]) -> Result<Variant, VbaError> {
        let [prompt_opt, buttons_opt, title_opt] = self.eval_named_resolved_args(["prompt", "buttons", "title"], frame, args)?;
        let prompt = prompt_opt.map(|v| v.to_vba_string()).transpose()?.unwrap_or_default();
        let buttons = buttons_opt.map(|v| v.to_i64()).transpose()?.unwrap_or(0);
        let title = title_opt.map(|v| v.to_vba_string()).transpose()?;
        Ok(Variant::Int(self.host.msg_box(&prompt, buttons, title.as_deref())?))
    }

    fn call_inputbox(&mut self, frame: &mut Frame, args: &[CallArg]) -> Result<Variant, VbaError> {
        let [prompt_opt, title_opt, default_opt] = self.eval_named_resolved_args(["prompt", "title", "default"], frame, args)?;
        let prompt = prompt_opt.map(|v| v.to_vba_string()).transpose()?.unwrap_or_default();
        let title = title_opt.map(|v| v.to_vba_string()).transpose()?;
        let default = default_opt.map(|v| v.to_vba_string()).transpose()?;
        Ok(Variant::String(self.host.input_box(&prompt, title.as_deref(), default.as_deref())?))
    }

    fn eval_named_resolved_args<const N: usize>(
        &mut self,
        names: [&str; N],
        frame: &mut Frame,
        args: &[CallArg],
    ) -> Result<[Option<Variant>; N], VbaError> {
        let mut slots: [Option<Variant>; N] = std::array::from_fn(|_| None);
        for (pos_idx, arg) in args.iter().enumerate() {
            let target = if let Some(name) = &arg.name {
                names
                    .iter()
                    .position(|n| n.eq_ignore_ascii_case(name))
                    .ok_or_else(|| VbaError::Runtime { number: 448, message: format!("named argument `{name}` not found") })?
            } else {
                if pos_idx >= N {
                    return Err(VbaError::Runtime { number: 450, message: "wrong number of arguments".into() });
                }
                pos_idx
            };
            if let Some(expr) = &arg.value {
                slots[target] = Some(self.eval_expr_value(frame, expr)?);
            }
        }
        Ok(slots)
    }

    fn try_host_root_call(&mut self, frame: &mut Frame, name: &str, args: &[CallArg]) -> Result<Option<Variant>, VbaError> {
        match name.to_ascii_lowercase().as_str() {
            "range" => {
                let vals = self.eval_arg_values(frame, args)?;
                if vals.is_empty() || vals.len() > 2 {
                    return Err(VbaError::Runtime { number: 450, message: "Range requires 1 or 2 arguments".into() });
                }
                Ok(Some(Variant::Object(self.host.range(None, &vals[0], vals.get(1))?)))
            }
            "cells" => {
                let vals = self.eval_arg_values_resolved(frame, args)?;
                Ok(Some(Variant::Object(self.host.cells(None, vals.first(), args.get(1).and(vals.get(1)))?)))
            }
            "worksheets" | "sheets" => {
                let vals = self.eval_arg_values_resolved(frame, args)?;
                let key = vals.first().ok_or_else(|| VbaError::Runtime { number: 450, message: "missing sheet key".into() })?;
                Ok(Some(Variant::Object(self.host.worksheet(None, key)?)))
            }
            "workbooks" => {
                let vals = self.eval_arg_values_resolved(frame, args)?;
                let key = vals.first().ok_or_else(|| VbaError::Runtime { number: 450, message: "missing workbook key".into() })?;
                Ok(Some(Variant::Object(self.host.workbook(key)?)))
            }
            "msgbox" => self.call_msgbox(frame, args).map(Some),
            "inputbox" => self.call_inputbox(frame, args).map(Some),
            _ => Ok(None),
        }
    }

    fn prepare_proc_args(&mut self, frame: &mut Frame, mi: usize, pi: usize, args: &[CallArg]) -> Result<Vec<PassedArg>, VbaError> {
        let params = self.program.modules[mi].procs[pi].decl.params.clone();
        let has_named = args.iter().any(|a| a.name.is_some());
        if has_named {
            return self.prepare_named_proc_args(frame, &params, args);
        }
        let mut out = Vec::with_capacity(args.len());
        for (idx, arg) in args.iter().enumerate() {
            let mode = params.get(idx).map_or(PassMode::ByVal, |p| p.mode);
            out.push(self.eval_one_proc_arg(frame, mode, arg)?);
        }
        Ok(out)
    }

    fn prepare_named_proc_args(
        &mut self,
        frame: &mut Frame,
        params: &[crate::ast::ParamDecl],
        args: &[CallArg],
    ) -> Result<Vec<PassedArg>, VbaError> {
        let mut slots: Vec<Option<PassedArg>> = (0..params.len()).map(|_| None).collect();
        for (pos_idx, arg) in args.iter().enumerate() {
            let idx = if let Some(name) = &arg.name {
                params
                    .iter()
                    .position(|p| p.name.eq_ignore_ascii_case(name))
                    .ok_or_else(|| VbaError::Runtime { number: 448, message: format!("named argument `{name}` not found") })?
            } else {
                pos_idx
            };
            if idx >= params.len() {
                return Err(VbaError::Runtime { number: 450, message: "too many arguments".into() });
            }
            slots[idx] = Some(self.eval_one_proc_arg(frame, params[idx].mode, arg)?);
        }
        while slots.last().is_some_and(Option::is_none) {
            slots.pop();
        }
        Ok(slots.into_iter().map(|s| s.unwrap_or(PassedArg { slot: None, value: None })).collect())
    }

    fn eval_one_proc_arg(&mut self, frame: &mut Frame, mode: PassMode, arg: &CallArg) -> Result<PassedArg, VbaError> {
        let Some(expr) = &arg.value else {
            return Ok(PassedArg { slot: None, value: None });
        };
        if mode == PassMode::ByRef
            && let Expr::Ident(var_name) = expr
            && lookup_constant(var_name).is_none()
        {
            let slot = self.ensure_slot(frame, var_name);
            let val = self.slots[slot].clone();
            return Ok(PassedArg { slot: Some(slot), value: Some(val) });
        }
        let val = self.eval_expr(frame, expr)?;
        Ok(PassedArg { slot: None, value: Some(val) })
    }

    fn eval_stdlib_args(&mut self, frame: &mut Frame, name: &str, args: &[CallArg]) -> Result<Vec<Option<Variant>>, VbaError> {
        let lower = name.to_ascii_lowercase();
        if matches!(lower.as_str(), "isobject" | "isarray" | "array" | "vartype" | "typename" | "filter") {
            return self.eval_arg_values_opt(frame, args);
        }
        if matches!(lower.as_str(), "iif" | "choose") {
            let mut out = self.eval_arg_values_opt(frame, args)?;
            if let Some(Some(first)) = out.first_mut() {
                *first = self.resolve_default_value(first.clone())?;
            }
            return Ok(out);
        }
        self.eval_arg_values_opt_resolved(frame, args)
    }

    fn eval_builtin_args(&mut self, frame: &mut Frame, obj: ObjectHandle, member: &str, args: &[CallArg]) -> Result<Vec<NamedArg>, VbaError> {
        let mut out = Vec::with_capacity(args.len());
        for (idx, a) in args.iter().enumerate() {
            let val = match &a.value {
                Some(e) => {
                    let keep = self.builtins.arg_keeps_object(obj, member, idx, a.name.as_deref());
                    if keep { Some(self.eval_expr(frame, e)?) } else { Some(self.eval_expr_value(frame, e)?) }
                }
                None => None,
            };
            out.push((a.name.clone(), val));
        }
        Ok(out)
    }

    fn eval_array_indices(&mut self, vals: &[Variant]) -> Result<Vec<i64>, VbaError> {
        let mut indices = Vec::with_capacity(vals.len());
        for v in vals {
            let resolved = self.resolve_default_value(v.clone())?;
            indices.push(resolved.to_i64()?);
        }
        Ok(indices)
    }

    fn resolve_variant_slice(&mut self, vals: &[Variant]) -> Result<Vec<Variant>, VbaError> {
        let mut out = Vec::with_capacity(vals.len());
        for v in vals {
            out.push(self.resolve_default_value(v.clone())?);
        }
        Ok(out)
    }

    fn eval_arg_values(&mut self, frame: &mut Frame, args: &[CallArg]) -> Result<Vec<Variant>, VbaError> {
        let mut out = Vec::with_capacity(args.len());
        for a in args {
            let v = match &a.value {
                Some(e) => self.eval_expr(frame, e)?,
                None => Variant::Empty,
            };
            out.push(v);
        }
        Ok(out)
    }

    fn eval_arg_values_resolved(&mut self, frame: &mut Frame, args: &[CallArg]) -> Result<Vec<Variant>, VbaError> {
        let mut out = Vec::with_capacity(args.len());
        for a in args {
            let v = match &a.value {
                Some(e) => self.eval_expr_value(frame, e)?,
                None => Variant::Empty,
            };
            out.push(v);
        }
        Ok(out)
    }

    fn eval_arg_values_opt(&mut self, frame: &mut Frame, args: &[CallArg]) -> Result<Vec<Option<Variant>>, VbaError> {
        let mut out = Vec::with_capacity(args.len());
        for a in args {
            let v = match &a.value {
                Some(e) => Some(self.eval_expr(frame, e)?),
                None => None,
            };
            out.push(v);
        }
        Ok(out)
    }

    fn eval_arg_values_opt_resolved(&mut self, frame: &mut Frame, args: &[CallArg]) -> Result<Vec<Option<Variant>>, VbaError> {
        let mut out = Vec::with_capacity(args.len());
        for a in args {
            let v = match &a.value {
                Some(e) => Some(self.eval_expr_value(frame, e)?),
                None => None,
            };
            out.push(v);
        }
        Ok(out)
    }

    fn find_slot(&self, frame: &Frame, name: &str) -> Option<usize> {
        let lower = name.to_ascii_lowercase();
        if let Some(&s) = frame.vars.get(&lower) {
            return Some(s);
        }
        if let Some(&s) = self.module_vars[frame.module_idx].get(&lower) {
            return Some(s);
        }
        for (mi, globals) in self.module_vars.iter().enumerate() {
            if mi != frame.module_idx
                && let Some(&s) = globals.get(&lower)
            {
                return Some(s);
            }
        }
        None
    }

    fn ensure_slot(&mut self, frame: &mut Frame, name: &str) -> usize {
        if let Some(slot) = self.find_slot(frame, name) {
            return slot;
        }
        let slot = self.alloc_slot(Variant::Empty);
        frame.vars.insert(name.to_ascii_lowercase(), slot);
        slot
    }

    fn get_var_val(&self, frame: &Frame, name: &str) -> Result<Option<Variant>, VbaError> {
        Ok(self.find_slot(frame, name).map(|s| self.slots[s].clone()))
    }

    fn read_ident_var(&mut self, frame: &mut Frame, name: &str) -> Result<Variant, VbaError> {
        self.eval_ident(frame, name)
    }

    fn set_local_slot(&mut self, frame: &mut Frame, name: &str, value: Variant) {
        let lower = name.to_ascii_lowercase();
        if let Some(&slot) = frame.vars.get(&lower) {
            self.slots[slot] = value;
        } else {
            let slot = self.alloc_slot(value);
            frame.vars.insert(lower, slot);
        }
    }

    fn write_ident_var(&mut self, frame: &mut Frame, name: &str, value: Variant) -> Result<(), VbaError> {
        frame.missing_params.remove(&name.to_ascii_lowercase());
        if let Some(slot) = self.find_slot(frame, name) {
            self.slots[slot] = value;
            return Ok(());
        }
        if self.program.modules[frame.module_idx].option_explicit {
            return Err(VbaError::Runtime { number: 500, message: format!("variable `{name}` not defined (Option Explicit)") });
        }
        let slot = self.alloc_slot(value);
        frame.vars.insert(name.to_ascii_lowercase(), slot);
        Ok(())
    }
}

fn is_vba_namespace(name: &str) -> bool {
    name.eq_ignore_ascii_case("vba") || name.eq_ignore_ascii_case("interaction") || name.eq_ignore_ascii_case("filesystem")
}

fn is_scalar_declared_type(type_name: Option<&str>) -> bool {
    let Some(ty) = type_name else {
        return false;
    };
    matches!(
        ty.to_ascii_lowercase().as_str(),
        "double" | "single" | "currency" | "integer" | "long" | "longlong" | "byte" | "boolean" | "string" | "date"
    )
}

fn coerce_to_declared_type(val: Variant, type_name: Option<&str>) -> Result<Variant, VbaError> {
    let Some(ty) = type_name else {
        return Ok(val);
    };
    match ty.to_ascii_lowercase().as_str() {
        "double" | "single" | "currency" => Ok(Variant::Double(val.to_f64()?)),
        "integer" | "long" | "longlong" | "byte" => Ok(Variant::Int(val.to_i64()?)),
        "boolean" => Ok(Variant::Bool(val.to_bool()?)),
        "string" => Ok(Variant::String(val.to_vba_string()?)),
        "date" => Ok(Variant::Date(val.to_date_serial()?)),
        _ => Ok(val),
    }
}

fn is_fatal_error(e: &VbaError) -> bool {
    matches!(e, VbaError::BudgetExceeded(_) | VbaError::CallDepthExceeded(_) | VbaError::SecurityBlocked(_))
}

fn eval_binary(op: BinaryOp, l: &Variant, r: &Variant) -> Result<Variant, VbaError> {
    match op {
        BinaryOp::Add => l.add(r),
        BinaryOp::Sub => l.sub(r),
        BinaryOp::Mul => l.mul(r),
        BinaryOp::Div => l.div(r),
        BinaryOp::IntDiv => l.int_div(r),
        BinaryOp::Mod => l.modulo(r),
        BinaryOp::Pow => l.pow(r),
        BinaryOp::Concat => l.concat(r),
        BinaryOp::Cmp(cmp) => l.compare_op(cmp, r),
        BinaryOp::Is => match (l, r) {
            (Variant::Object(a), Variant::Object(b)) => Ok(Variant::Bool(a == b)),
            _ => Err(VbaError::Runtime { number: 424, message: "`Is` requires object operands".into() }),
        },
        BinaryOp::And => l.bit_and(r),
        BinaryOp::Or => l.bit_or(r),
        BinaryOp::Xor => l.bit_xor(r),
        BinaryOp::Eqv => l.bit_eqv(r),
        BinaryOp::Imp => l.bit_imp(r),
    }
}

#[cfg(test)]
mod tests {
    use std::collections::HashMap;

    use super::{VbaProgram, Vm, VmConfig, run_source_function};
    use crate::error::VbaError;
    use crate::host::VbaHost;
    use crate::variant::{ObjectHandle, Variant};

    #[test]
    fn executes_byref_byval_loops_select_and_arrays() -> Result<(), Box<dyn std::error::Error>> {
        let src = r#"
Sub Bump(ByVal a, b)
    a = a + 100
    b = b + 10
End Sub

Public Function Compute(n As Long) As Long
    Dim x As Long, y As Long, i As Long, total As Long
    x = 1
    y = 2
    Bump x, y
    ' x stays 1 (ByVal), y becomes 12 (ByRef)
    total = x + y
    For i = 1 To n
        If i = 4 Then Exit For
        total = total + i
    Next i
    Select Case total
        Case 1 To 18
            total = total * 2
        Case Is >= 19
            total = total + 100
    End Select
    Compute = total
End Function

Public Function SumArr() As Long
    Dim arr(1 To 3) As Long
    Dim item, s As Long
    arr(1) = 10
    arr(2) = 20
    arr(3) = 30
    For Each item In arr
        s = s + item
    Next item
    SumArr = s
End Function
"#;
        // n=5 -> For adds 1+2+3=6 (exits on 4), total=13+6=19 >= 19 -> 119
        assert_eq!(run_source_function(src, "Compute", &[Variant::Int(5)])?, Variant::Int(119));
        assert_eq!(run_source_function(src, "SumArr", &[])?, Variant::Int(60));
        Ok(())
    }

    #[test]
    fn handles_on_error_resume_next_and_goto_label() -> Result<(), Box<dyn std::error::Error>> {
        let src = r#"
Public Function SafeDiv(a As Double, b As Double) As Double
    On Error GoTo BadDiv
    SafeDiv = a / b
    Exit Function
BadDiv:
    SafeDiv = -999
End Function

Public Function ResumeNextTest() As Long
    Dim x As Long
    On Error Resume Next
    x = 1 / 0
    ResumeNextTest = Err.Number
End Function
"#;
        assert_eq!(run_source_function(src, "SafeDiv", &[Variant::Double(10.0), Variant::Double(2.0)])?, Variant::Double(5.0));
        assert_eq!(run_source_function(src, "SafeDiv", &[Variant::Double(10.0), Variant::Double(0.0)])?, Variant::Double(-999.0));
        assert_eq!(run_source_function(src, "ResumeNextTest", &[])?, Variant::Int(11));
        Ok(())
    }

    #[test]
    fn enforces_instruction_budget_even_with_on_error_resume_next() -> Result<(), Box<dyn std::error::Error>> {
        let src = r#"
Public Function Spin() As Long
    On Error Resume Next
    Do
        Spin = Spin + 1
    Loop
End Function
"#;
        let prog = VbaProgram::compile_source(src)?;
        let mut host = crate::host::NoOpHost;
        let mut vm = Vm::new(&prog, &mut host, VmConfig { max_instructions: 500, max_call_depth: 32, ..VmConfig::default() })?;
        let err = vm.call_function("Spin", &[]).err().ok_or("expected budget error")?;
        assert!(matches!(err, VbaError::BudgetExceeded(500)), "{err:?}");
        Ok(())
    }

    #[test]
    fn interacts_with_decoupled_mock_host() -> Result<(), Box<dyn std::error::Error>> {
        struct MockHost {
            cells: HashMap<String, Variant>,
        }
        impl VbaHost for MockHost {
            fn range(&mut self, _sheet: Option<ObjectHandle>, arg1: &Variant, _arg2: Option<&Variant>) -> Result<ObjectHandle, VbaError> {
                let addr = arg1.to_vba_string()?;
                if addr.eq_ignore_ascii_case("A1") {
                    Ok(ObjectHandle(1))
                } else {
                    Ok(ObjectHandle(2))
                }
            }
            fn get_property(&mut self, obj: ObjectHandle, member: &str, _args: &[Variant]) -> Result<Variant, VbaError> {
                if member.eq_ignore_ascii_case("Value") {
                    let key = if obj.0 == 1 { "A1" } else { "B1" };
                    Ok(self.cells.get(key).cloned().unwrap_or(Variant::Empty))
                } else {
                    Err(VbaError::HostUnsupported(member.to_string()))
                }
            }
            fn set_property(&mut self, obj: ObjectHandle, member: &str, _args: &[Variant], value: Variant) -> Result<(), VbaError> {
                if member.eq_ignore_ascii_case("Value") {
                    let key = if obj.0 == 1 { "A1" } else { "B1" };
                    self.cells.insert(key.to_string(), value);
                    Ok(())
                } else {
                    Err(VbaError::HostUnsupported(member.to_string()))
                }
            }
        }
        let src = r#"
Sub CopyAndDouble()
    Range("B1").Value = Range("A1").Value * 2
End Sub
"#;
        let prog = VbaProgram::compile_source(src)?;
        let mut host = MockHost { cells: HashMap::from([("A1".to_string(), Variant::Int(21))]) };
        let mut vm = Vm::new(&prog, &mut host, VmConfig::default())?;
        vm.call_sub("CopyAndDouble", &[])?;
        assert_eq!(host.cells.get("B1"), Some(&Variant::Int(42)));
        Ok(())
    }

    #[test]
    fn sandbox_policy_blocks_dangerous_apis_and_cannot_be_caught() -> Result<(), Box<dyn std::error::Error>> {
        let cases = [
            ("ShellStmt", "Shell \"calc.exe\""),
            ("ShellExpr", "Dim x: x = Shell(\"calc.exe\")"),
            ("VbaShell", "VBA.Shell \"calc.exe\""),
            ("KillStmt", "Kill \"secret.txt\""),
            ("FileCopyStmt", "FileCopy \"a.txt\", \"b.txt\""),
            ("RmDirStmt", "RmDir \"tmp\""),
            ("MkDirStmt", "MkDir \"tmp\""),
            ("OpenStmt", "Open \"a.txt\" For Output As #1"),
            ("OpenInline", "If True Then Open \"a.txt\" For Input As #2"),
            ("GetObj", "Dim o: Set o = GetObject(\"winmgmts:\")"),
            ("WshCreate", "Dim o: Set o = CreateObject(\"WScript.Shell\")"),
            ("FsoCreate", "Dim o: Set o = CreateObject(\"Scripting.FileSystemObject\")"),
            ("AdodbCreate", "Dim o: Set o = CreateObject(\"ADODB.Stream\")"),
            ("VbaCreate", "Dim o: Set o = VBA.CreateObject(\"WScript.Shell\")"),
            ("NewUnsafe", "Dim o: Set o = New WScript.Shell"),
            ("DimNewUnsafe", "Dim o As New Scripting.FileSystemObject"),
        ];
        for (name, body) in cases {
            let src = format!("Sub {name}()\n    On Error Resume Next\n    {body}\nEnd Sub\n");
            let prog = VbaProgram::compile_source(&src)?;
            let mut host = crate::host::NoOpHost;
            let mut vm = Vm::new(&prog, &mut host, VmConfig::default())?;
            let err = vm.call_sub(name, &[]).err().ok_or_else(|| format!("expected SecurityBlocked for {name}"))?;
            assert!(matches!(err, VbaError::SecurityBlocked(_)), "{name}: got {err:?}");
        }

        // Also verify On Error GoTo cannot catch SecurityBlocked across nested calls
        let nested = r#"
Sub Inner()
    Shell "sh"
End Sub
Sub Outer()
    On Error GoTo Catch
    Inner
    Exit Sub
Catch:
    Dim x: x = 1
End Sub
"#;
        let prog = VbaProgram::compile_source(nested)?;
        let mut host = crate::host::NoOpHost;
        let mut vm = Vm::new(&prog, &mut host, VmConfig::default())?;
        let err = vm.call_sub("Outer", &[]).err().ok_or("expected SecurityBlocked")?;
        assert!(matches!(err, VbaError::SecurityBlocked(_)), "{err:?}");
        Ok(())
    }

    #[test]
    fn builtin_collection_new_dim_new_methods_and_for_each() -> Result<(), Box<dyn std::error::Error>> {
        let src = r#"
Public Function TestCollection() As String
    Dim c As New Collection
    Dim c2 As Collection
    Set c2 = New Collection
    c.Add "beta", "k2"
    c.Add "alpha", "k1", 1
    c.Add "gamma", "k3", , "k2"
    c.Add Item:="delta", Key:="k4", After:="k3"
    c2.Add c.Item("K1")
    c2.Add c(3)
    c.Remove "k2"
    Dim item, acc As String
    For Each item In c
        acc = acc & item & ","
    Next item
    ' Duplicate key triggers catchable error 457
    On Error Resume Next
    c.Add "dup", "K1"
    Dim dupErr As Long
    dupErr = Err.Number
    On Error GoTo 0
    TestCollection = acc & "|" & c.Count & "|" & c2(1) & ":" & c2(2) & "|" & dupErr
End Function
"#;
        assert_eq!(
            run_source_function(src, "TestCollection", &[])?,
            Variant::String("alpha,gamma,delta,|3|alpha:gamma|457".into())
        );
        Ok(())
    }

    #[test]
    fn builtin_scripting_dictionary_full_api() -> Result<(), Box<dyn std::error::Error>> {
        let src = r#"
Public Function TestDictionary() As String
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    d.Add "Apple", 10
    d.Item("Banana") = 20
    d("Cherry") = 30
    d.Item("apple") = 15
    Dim hasLower As Boolean
    hasLower = d.Exists("APPLE")
    Dim ks, vs
    ks = d.Keys
    vs = d.Items
    Dim k, joined As String
    For Each k In d
        joined = joined & k & "=" & d(k) & ";"
    Next k
    Dim cBefore As Long
    cBefore = d.Count
    d.Remove "banana"
    Dim cMid As Long
    cMid = d.Count
    d.RemoveAll
    TestDictionary = joined & "|" & hasLower & "|" & ks(0) & ":" & vs(1) & "|" & cBefore & ":" & cMid & ":" & d.Count & ":" & d.CompareMode
End Function
"#;
        assert_eq!(
            run_source_function(src, "TestDictionary", &[])?,
            Variant::String("Apple=15;Banana=20;Cherry=30;|True|Apple:20|3:2:0:1".into())
        );
        Ok(())
    }

    #[test]
    fn builtin_vbscript_regexp_test_replace_and_execute() -> Result<(), Box<dyn std::error::Error>> {
        let src = r#"
Public Function TestRegExp() As String
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "([a-z]+)=([0-9]+)"
    re.Global = True
    re.IgnoreCase = True
    re.Multiline = True
    Dim matched As Boolean
    matched = re.Test("café Foo=12 Bar=345")
    Dim replaced As String
    replaced = re.Replace("Foo=12 Bar=345", "$1:$2")
    Dim ms, m, summary As String
    Set ms = re.Execute("café Foo=12 Bar=345")
    For Each m In ms
        summary = summary & m & "@" & m.FirstIndex & "/" & m.Length & "(" & m.SubMatches(0) & ":" & m.SubMatches(1) & ");"
    Next m
    TestRegExp = matched & "|" & replaced & "|" & ms.Count & "|" & ms(1).Value & "|" & summary
End Function
"#;
        assert_eq!(
            run_source_function(src, "TestRegExp", &[])?,
            Variant::String("True|Foo:12 Bar:345|2|Bar=345|Foo=12@5/6(Foo:12);Bar=345@12/7(Bar:345);".into())
        );
        Ok(())
    }

    #[test]
    fn excel_object_model_ergonomics_default_value_and_chains() -> Result<(), Box<dyn std::error::Error>> {
        #[derive(Clone, Debug, PartialEq, Eq)]
        enum Obj {
            App,
            Sheet(String),
            Cell { sheet: String, row: i64, col: i64 },
            Interior { sheet: String, row: i64, col: i64 },
        }
        struct RichHost {
            objs: Vec<Obj>,
            cells: HashMap<(String, i64, i64), Variant>,
            colors: HashMap<(String, i64, i64), i64>,
            calc_mode: i64,
        }
        impl RichHost {
            fn push(&mut self, o: Obj) -> ObjectHandle {
                self.objs.push(o);
                ObjectHandle(self.objs.len() as u64)
            }
            fn get(&self, h: ObjectHandle) -> Result<Obj, VbaError> {
                let idx = usize::try_from(h.0).ok().and_then(|n| n.checked_sub(1));
                idx.and_then(|i| self.objs.get(i)).cloned().ok_or_else(|| VbaError::Runtime { number: 424, message: "bad handle".into() })
            }
            fn parse_a1(addr: &str) -> (i64, i64) {
                let b = addr.as_bytes();
                let col = i64::from(b[0].to_ascii_uppercase() - b'A') + 1;
                let row = addr[1..].parse::<i64>().unwrap_or(1);
                (row, col)
            }
        }
        impl VbaHost for RichHost {
            fn application(&mut self) -> Result<ObjectHandle, VbaError> {
                Ok(self.push(Obj::App))
            }
            fn worksheet(&mut self, _wb: Option<ObjectHandle>, key: &Variant) -> Result<ObjectHandle, VbaError> {
                Ok(self.push(Obj::Sheet(key.to_vba_string()?)))
            }
            fn range(&mut self, sheet: Option<ObjectHandle>, arg1: &Variant, _arg2: Option<&Variant>) -> Result<ObjectHandle, VbaError> {
                let sh = match sheet.and_then(|h| self.get(h).ok()) {
                    Some(Obj::Sheet(s)) => s,
                    _ => "Sheet1".to_string(),
                };
                let (row, col) = Self::parse_a1(&arg1.to_vba_string()?);
                Ok(self.push(Obj::Cell { sheet: sh, row, col }))
            }
            fn cells(&mut self, sheet: Option<ObjectHandle>, row: Option<&Variant>, col: Option<&Variant>) -> Result<ObjectHandle, VbaError> {
                let sh = match sheet.and_then(|h| self.get(h).ok()) {
                    Some(Obj::Sheet(s)) => s,
                    _ => "Sheet1".to_string(),
                };
                let r = row.map(Variant::to_i64).transpose()?.unwrap_or(1);
                let c = col.map(Variant::to_i64).transpose()?.unwrap_or(1);
                Ok(self.push(Obj::Cell { sheet: sh, row: r, col: c }))
            }
            fn get_property(&mut self, object: ObjectHandle, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
                let obj = self.get(object)?;
                match (obj, member.to_ascii_lowercase().as_str()) {
                    (Obj::App, "calculation") => Ok(Variant::Int(self.calc_mode)),
                    (Obj::Cell { sheet, row, col }, "value") => {
                        Ok(self.cells.get(&(sheet, row, col)).cloned().unwrap_or(Variant::Empty))
                    }
                    (Obj::Cell { row, .. }, "row") => Ok(Variant::Int(row)),
                    (Obj::Cell { sheet, row, col }, "offset") => {
                        let dr = args.first().map(Variant::to_i64).transpose()?.unwrap_or(0);
                        let dc = args.get(1).map(Variant::to_i64).transpose()?.unwrap_or(0);
                        Ok(Variant::Object(self.push(Obj::Cell { sheet, row: row + dr, col: col + dc })))
                    }
                    (Obj::Cell { sheet, row, col }, "end") => {
                        let dir = args.first().map(Variant::to_i64).transpose()?.unwrap_or(0);
                        let mut r = row;
                        if dir == -4121 {
                            while self.cells.contains_key(&(sheet.clone(), r + 1, col)) {
                                r += 1;
                            }
                        }
                        Ok(Variant::Object(self.push(Obj::Cell { sheet, row: r, col })))
                    }
                    (Obj::Cell { sheet, row, col }, "interior") => {
                        Ok(Variant::Object(self.push(Obj::Interior { sheet, row, col })))
                    }
                    (Obj::Interior { sheet, row, col }, "color") => {
                        Ok(Variant::Int(*self.colors.get(&(sheet, row, col)).unwrap_or(&0)))
                    }
                    _ => Err(VbaError::HostUnsupported(member.to_string())),
                }
            }
            fn set_property(&mut self, object: ObjectHandle, member: &str, _args: &[Variant], value: Variant) -> Result<(), VbaError> {
                let obj = self.get(object)?;
                match (obj, member.to_ascii_lowercase().as_str()) {
                    (Obj::App, "calculation") => {
                        self.calc_mode = value.to_i64()?;
                        Ok(())
                    }
                    (Obj::Cell { sheet, row, col }, "value") => {
                        self.cells.insert((sheet, row, col), value);
                        Ok(())
                    }
                    (Obj::Interior { sheet, row, col }, "color") => {
                        self.colors.insert((sheet, row, col), value.to_i64()?);
                        Ok(())
                    }
                    _ => Err(VbaError::HostUnsupported(member.to_string())),
                }
            }
            fn call_method(&mut self, object: ObjectHandle, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
                if member.eq_ignore_ascii_case("copy")
                    && let Obj::Cell { sheet: s1, row: r1, col: c1 } = self.get(object)?
                    && let Some(Variant::Object(dest_h)) = args.first()
                    && let Obj::Cell { sheet: s2, row: r2, col: c2 } = self.get(*dest_h)?
                {
                    let val = self.cells.get(&(s1, r1, c1)).cloned().unwrap_or(Variant::Empty);
                    self.cells.insert((s2, r2, c2), val);
                    return Ok(Variant::Empty);
                }
                Err(VbaError::HostUnsupported(member.to_string()))
            }
        }

        let src = r#"
Public Function RunExcelOps() As String
    Application.Calculation = xlCalculationManual
    Range("A1") = 42
    Range("A2") = 10
    Range("A3") = 20
    Cells(1, 2) = "hi"
    Dim r As Range
    Set r = Range("A1")
    Dim isObj As Boolean
    isObj = IsObject(r)
    Dim scalarVal As Long
    scalarVal = r
    r = r + 8
    Worksheets("Sheet2").Range("A1").Value = 5
    Worksheets("Sheet2").Range("B1") = 7
    Range("A1").Offset(1, 2) = 99
    Dim offVal As Long
    offVal = Range("A1").Offset(1, 2).Value
    Dim lastRow As Long
    lastRow = Range("A1").End(xlDown).Row
    Range("A1").Copy Range("D1")
    Cells(2, 3).Interior.Color = RGB(255, 0, 0)
    Dim cmp As Boolean
    cmp = (Range("A1") = 50) And (Len(Range("B1")) = 2)
    RunExcelOps = isObj & "|" & scalarVal & "|" & Range("A1") & "|" & (Range("B1") & "!") & "|" & offVal & "|" & lastRow & "|" & Range("D1") & "|" & cmp
End Function
"#;
        let prog = VbaProgram::compile_source(src)?;
        let mut host = RichHost { objs: Vec::new(), cells: HashMap::new(), colors: HashMap::new(), calc_mode: -4105 };
        let mut vm = Vm::new(&prog, &mut host, VmConfig::default())?;
        let out = vm.call_function("RunExcelOps", &[])?;
        assert!(vm.instructions_executed() > 0);
        assert_eq!(out, Variant::String("True|42|50|hi!|99|3|50|True".into()));
        assert_eq!(host.calc_mode, -4135);
        assert_eq!(host.cells.get(&("Sheet2".into(), 1, 1)), Some(&Variant::Int(5)));
        assert_eq!(host.cells.get(&("Sheet2".into(), 1, 2)), Some(&Variant::Int(7)));
        assert_eq!(host.colors.get(&("Sheet1".into(), 2, 3)), Some(&255));
        Ok(())
    }

    #[test]
    fn program_introspection_and_module_event_entrypoints() -> Result<(), Box<dyn std::error::Error>> {
        use crate::ovba::{ModuleKind, VbaModule, VbaProject};

        struct EventHost {
            log: Vec<String>,
        }
        impl VbaHost for EventHost {
            fn get_property(&mut self, object: ObjectHandle, member: &str, _args: &[Variant]) -> Result<Variant, VbaError> {
                if member.eq_ignore_ascii_case("Address") {
                    Ok(Variant::String(format!("H{}", object.0)))
                } else {
                    Err(VbaError::HostUnsupported(member.to_string()))
                }
            }
            fn msg_box(&mut self, prompt: &str, _buttons: i64, _title: Option<&str>) -> Result<i64, VbaError> {
                self.log.push(prompt.to_string());
                Ok(1)
            }
        }

        let proj = VbaProject::from_source_modules(vec![
            VbaModule {
                name: "Module1".into(),
                stream_name: "Module1".into(),
                kind: ModuleKind::Standard,
                source: r#"
Public Sub RunReport()
    MsgBox "report"
End Sub
Public Sub WithOptional(Optional x As Long = 1)
End Sub
Public Sub NeedsArg(ByVal x As Long)
End Sub
Private Sub HiddenSub()
End Sub
Public Function NotASub() As Long
    NotASub = 1
End Function
"#
                .into(),
            },
            VbaModule {
                name: "ThisWorkbook".into(),
                stream_name: "ThisWorkbook".into(),
                kind: ModuleKind::Document,
                source: r#"
Private Sub Workbook_Open()
    MsgBox "opened"
End Sub
"#
                .into(),
            },
            VbaModule {
                name: "Sheet1".into(),
                stream_name: "Sheet1".into(),
                kind: ModuleKind::Document,
                source: r#"
Private Sub Worksheet_Change(ByVal Target As Range)
    MsgBox "changed:" & Target.Address
End Sub
"#
                .into(),
            },
        ]);

        let prog = VbaProgram::compile_project(&proj)?;
        let subs = prog.public_subs();
        let names: Vec<(&str, &str)> = subs.iter().map(|s| (s.module.as_str(), s.name.as_str())).collect();
        assert_eq!(names, vec![("Module1", "RunReport"), ("Module1", "WithOptional")]);

        assert!(prog.has_module_proc("thisworkbook", "workbook_open"));
        assert!(prog.has_module_proc("Sheet1", "Worksheet_Change"));
        assert!(!prog.has_module_proc("Sheet1", "Workbook_Open"));

        let mut host = EventHost { log: Vec::new() };
        let mut vm = Vm::new(&prog, &mut host, VmConfig::default())?;
        vm.call_module_sub("ThisWorkbook", "Workbook_Open", &[])?;
        vm.call_module_sub("Sheet1", "Worksheet_Change", &[Variant::Object(ObjectHandle(7))])?;
        assert!(vm.instructions_executed() > 0);
        assert_eq!(host.log, vec!["opened".to_string(), "changed:H7".to_string()]);
        Ok(())
    }

    #[test]
    fn executes_enum_paramarray_doevents_ismissing_rnd_and_proc_attributes() -> Result<(), Box<dyn std::error::Error>> {
        let src = r#"
Option Explicit

Public Enum Priority
    Low
    Medium = 5
    High
    Urgent = Medium + 10
End Enum

Public Function CheckEnums() As Long
    Dim p As Priority
    CheckEnums = Low + Medium + High + Priority.Urgent + p
End Function

Public Function SumAll(ByVal scale As Long, ParamArray nums() As Variant) As Long
Attribute SumAll.VB_ProcData.VB_Invoke_Func = " \n14"
    Dim i As Long, total As Long
    For i = LBound(nums) To UBound(nums)
        total = total + nums(i)
    Next i
    SumAll = total * scale
End Function

Public Function CheckMissing(Optional a, Optional b As Long = 7) As String
    Dim r1 As Boolean, r2 As Boolean
    r1 = IsMissing(a)
    r2 = IsMissing(b)
    CheckMissing = CStr(r1) & ":" & CStr(r2) & ":" & CStr(b)
End Function

Public Function CheckDoEventsAndRnd() As Boolean
    Dim r1 As Double, r2 As Double, r3 As Double, n As Long
    DoEvents
    n = DoEvents
    r1 = Rnd(-5)
    r2 = Rnd(0)
    r3 = Rnd(-5)
    Randomize 42
    Dim r4 As Double
    r4 = Rnd
    Dim today As Date
    today = Date
    CheckDoEventsAndRnd = (n = 0) And (r1 = r2) And (r1 = r3) And (r4 >= 0) And (r4 < 1) And (Year(today) >= 2024)
End Function

Public Sub SpinWithDoEvents()
    Do While True
        DoEvents
    Loop
End Sub
"#;
        // Low(0) + Medium(5) + High(6) + Priority.Urgent(15) + p(0) = 26
        assert_eq!(run_source_function(src, "CheckEnums", &[])?, Variant::Int(26));
        assert_eq!(
            run_source_function(src, "SumAll", &[Variant::Int(2), Variant::Int(3), Variant::Int(4), Variant::Int(5)])?,
            Variant::Int(24)
        );
        // Zero trailing args to ParamArray -> LBound=0, UBound=-1 -> loop doesn't execute -> 0
        assert_eq!(run_source_function(src, "SumAll", &[Variant::Int(10)])?, Variant::Int(0));

        assert_eq!(run_source_function(src, "CheckMissing", &[])?, Variant::String("True:False:7".into()));
        assert_eq!(run_source_function(src, "CheckMissing", &[Variant::Int(1)])?, Variant::String("False:False:7".into()));
        assert_eq!(run_source_function(src, "CheckDoEventsAndRnd", &[])?, Variant::Bool(true));

        let prog = VbaProgram::compile_source(src)?;
        let udfs = prog.public_udfs();
        let sum_udf = udfs.iter().find(|u| u.name == "SumAll").ok_or("SumAll udf")?;
        assert_eq!(sum_udf.min_args, 1);
        assert_eq!(sum_udf.max_args, usize::MAX);

        let mut host = crate::host::NoOpHost;
        let mut vm = Vm::new(&prog, &mut host, VmConfig::default().with_max_instructions(50))?;
        let err = vm.call_sub("SpinWithDoEvents", &[]);
        assert!(matches!(err, Err(VbaError::BudgetExceeded(50))));
        Ok(())
    }

    #[test]
    fn executes_debug_print_and_root_app_globals() -> Result<(), Box<dyn std::error::Error>> {
        struct GlobalHost {
            active_cell_val: Variant,
            selection_val: Variant,
            debug_lines: Vec<String>,
        }

        impl VbaHost for GlobalHost {
            fn application(&mut self) -> Result<ObjectHandle, VbaError> {
                Ok(ObjectHandle(1))
            }

            fn get_property(&mut self, object: ObjectHandle, member: &str, _args: &[Variant]) -> Result<Variant, VbaError> {
                match (object.0, member.to_ascii_lowercase().as_str()) {
                    (1, "activecell") => Ok(Variant::Object(ObjectHandle(10))),
                    (1, "selection") => Ok(Variant::Object(ObjectHandle(11))),
                    (1, "worksheetfunction") => Ok(Variant::Object(ObjectHandle(12))),
                    (10, "value") => Ok(self.active_cell_val.clone()),
                    (11, "value") => Ok(self.selection_val.clone()),
                    _ => Err(VbaError::HostUnsupported(member.into())),
                }
            }

            fn set_property(&mut self, object: ObjectHandle, member: &str, _args: &[Variant], value: Variant) -> Result<(), VbaError> {
                match (object.0, member.to_ascii_lowercase().as_str()) {
                    (10, "value") => {
                        self.active_cell_val = value;
                        Ok(())
                    }
                    (11, "value") => {
                        self.selection_val = value;
                        Ok(())
                    }
                    _ => Err(VbaError::HostUnsupported(member.into())),
                }
            }

            fn call_method(&mut self, object: ObjectHandle, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
                if object.0 == 12 && member.eq_ignore_ascii_case("sum") {
                    let mut total = 0.0;
                    for a in args {
                        total += a.to_f64()?;
                    }
                    return Ok(Variant::Double(total));
                }
                Err(VbaError::HostUnsupported(member.into()))
            }

            fn debug_print(&mut self, text: &str) {
                self.debug_lines.push(text.to_string());
            }
        }

        let src = r#"
Public Sub RunDemo()
    Dim x As Long, y As Long
    x = 10
    y = 20
    Debug.Print "x="; x, y
    If x = 10 Then Debug.Print "inline"; "!"
    ActiveCell.Value = WorksheetFunction.Sum(x, y, 5)
    Selection = ActiveCell.Value * 2
End Sub
"#;
        let prog = VbaProgram::compile_source(src)?;
        let mut host = GlobalHost { active_cell_val: Variant::Empty, selection_val: Variant::Empty, debug_lines: Vec::new() };
        let mut vm = Vm::new(&prog, &mut host, VmConfig::default())?;
        vm.call_sub("RunDemo", &[])?;

        assert_eq!(host.debug_lines, vec!["x=10\t20".to_string(), "inline!".to_string()]);
        assert_eq!(host.active_cell_val, Variant::Double(35.0));
        assert_eq!(host.selection_val, Variant::Double(70.0));

        // Standalone scripts without a host must not fail on HostUnsupported when accessing ActiveCell-like names.
        let standalone = r#"
Public Function Standalone() As Long
    ActiveCell = 99
    Standalone = ActiveCell
End Function
"#;
        assert_eq!(run_source_function(standalone, "Standalone", &[])?, Variant::Int(99));
        Ok(())
    }
}
