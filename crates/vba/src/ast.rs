//! Abstract Syntax Tree for VBA modules, procedures, statements, and expressions.

use crate::lexer::Span;
use crate::variant::CmpOp;

/// Visibility of a module declaration or procedure.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum Visibility {
    #[default]
    Public,
    Private,
}

/// Parameter passing convention (VBA defaults to `ByRef`).
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum PassMode {
    #[default]
    ByRef,
    ByVal,
}

/// Procedure kind (`Sub` or `Function`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ProcKind {
    Sub,
    Function,
}

/// Parsed VBA module.
#[derive(Clone, Debug, PartialEq)]
pub struct ParsedModule {
    pub option_base: i64,
    pub option_explicit: bool,
    pub vars: Vec<VarDecl>,
    pub consts: Vec<ConstDecl>,
    pub enums: Vec<EnumDecl>,
    pub procs: Vec<ProcDecl>,
}

/// Variable declaration (`Dim x`, `Dim arr(1 To 5) As Double`, `Dim c As New Collection`, `ReDim`).
#[derive(Clone, Debug, PartialEq)]
pub struct VarDecl {
    pub name: String,
    pub visibility: Visibility,
    pub bounds: Option<Vec<(Option<Expr>, Expr)>>,
    pub is_dynamic_array: bool,
    pub is_new: bool,
    pub type_name: Option<String>,
}

#[derive(Clone, Debug, PartialEq)]
pub struct ConstDecl {
    pub name: String,
    pub visibility: Visibility,
    pub value: Expr,
}

/// Single member inside a VBA `Enum` block.
#[derive(Clone, Debug, PartialEq)]
pub struct EnumMemberDecl {
    pub name: String,
    pub value: Option<Expr>,
}

/// VBA `Enum <Name> ... End Enum` declaration.
#[derive(Clone, Debug, PartialEq)]
pub struct EnumDecl {
    pub name: String,
    pub visibility: Visibility,
    pub members: Vec<EnumMemberDecl>,
}

/// Procedure parameter declaration.
#[derive(Clone, Debug, PartialEq)]
pub struct ParamDecl {
    pub name: String,
    pub mode: PassMode,
    pub optional: bool,
    pub is_array: bool,
    pub is_param_array: bool,
    pub type_name: Option<String>,
    pub default: Option<Expr>,
}

/// `Sub` or `Function` procedure declaration.
#[derive(Clone, Debug, PartialEq)]
pub struct ProcDecl {
    pub kind: ProcKind,
    pub visibility: Visibility,
    pub name: String,
    pub params: Vec<ParamDecl>,
    pub return_type: Option<String>,
    pub body: Vec<Stmt>,
    pub span: Span,
}

/// Separator following an item in a `Debug.Print` statement.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum PrintSep {
    None,
    Semi,
    Comma,
}

/// Single expression item inside a `Debug.Print` statement.
#[derive(Clone, Debug, PartialEq)]
pub struct PrintItem {
    pub expr: Option<Expr>,
    pub sep: PrintSep,
}

/// VBA statement AST node.
#[derive(Clone, Debug, PartialEq)]
pub enum Stmt {
    Dim(Vec<VarDecl>),
    ReDim { preserve: bool, decls: Vec<VarDecl> },
    Const(Vec<ConstDecl>),
    Assign { target: Expr, value: Expr, is_set: bool },
    Call { callee: Expr, args: Vec<CallArg> },
    DebugPrint(Vec<PrintItem>),
    If { branches: Vec<(Expr, Vec<Stmt>)>, else_body: Vec<Stmt> },
    For { var: String, start: Expr, end: Expr, step: Option<Expr>, body: Vec<Stmt> },
    ForEach { var: String, iter: Expr, body: Vec<Stmt> },
    Do { pre_cond: Option<(bool, Expr)>, post_cond: Option<(bool, Expr)>, body: Vec<Stmt> },
    Select { expr: Expr, cases: Vec<(Vec<CaseArm>, Vec<Stmt>)>, else_body: Vec<Stmt> },
    With { expr: Expr, body: Vec<Stmt> },
    Exit(ExitKind),
    OnError(ErrorAction),
    Resume(ResumeTarget),
    GoTo(String),
    Label(String),
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ExitKind {
    Sub,
    Function,
    For,
    Do,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub enum ErrorAction {
    ResumeNext,
    GoToLabel(String),
    Reset,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub enum ResumeTarget {
    Retry,
    Next,
    Label(String),
}

#[derive(Clone, Debug, PartialEq)]
pub enum CaseArm {
    Value(Expr),
    Range(Expr, Expr),
    Is(CmpOp, Expr),
}

/// Argument in a procedure, method, or array-index call.
#[derive(Clone, Debug, PartialEq)]
pub struct CallArg {
    pub name: Option<String>,
    pub value: Option<Expr>,
}

/// Unary operators in VBA expressions.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum UnaryOp {
    Neg,
    Pos,
    Not,
}

/// Binary operators in VBA expressions.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum BinaryOp {
    Pow,
    Mul,
    Div,
    IntDiv,
    Mod,
    Add,
    Sub,
    Concat,
    Cmp(CmpOp),
    Is,
    And,
    Or,
    Xor,
    Eqv,
    Imp,
}

/// VBA expression AST node.
#[derive(Clone, Debug, PartialEq)]
pub enum Expr {
    Empty,
    Null,
    Nothing,
    Bool(bool),
    Int(i64),
    Double(f64),
    Str(String),
    Date(f64),
    Ident(String),
    New(String),
    WithMember(String),
    Member { object: Box<Expr>, member: String },
    CallOrIndex { callee: Box<Expr>, args: Vec<CallArg> },
    Unary { op: UnaryOp, expr: Box<Expr> },
    Binary { op: BinaryOp, lhs: Box<Expr>, rhs: Box<Expr> },
    Paren(Box<Expr>),
}
