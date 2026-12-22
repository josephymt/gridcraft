//! Recursive-descent parser for VBA modules, procedures, statements, and expressions.

use crate::ast::{
    BinaryOp, CallArg, CaseArm, ConstDecl, EnumDecl, EnumMemberDecl, ErrorAction, ExitKind, Expr, ParamDecl, ParsedModule, PassMode,
    PrintItem, PrintSep, ProcDecl, ProcKind, ResumeTarget, Stmt, UnaryOp, VarDecl, Visibility,
};
use crate::error::VbaError;
use crate::lexer::{Keyword, Span, Token, TokenKind, tokenize};
use crate::variant::CmpOp;

/// Parses a single VBA module source string into a [`ParsedModule`].
pub fn parse_module(source: &str) -> Result<ParsedModule, VbaError> {
    let cleaned = crate::userform::strip_userform_header(source);
    let tokens = tokenize(&cleaned)?;
    Parser::new(tokens).parse_module()
}

type ArrayBoundsResult = (Option<Vec<(Option<Expr>, Expr)>>, bool);

struct Parser {
    tokens: Vec<Token>,
    pos: usize,
}

impl Parser {
    fn new(tokens: Vec<Token>) -> Self {
        Self { tokens, pos: 0 }
    }

    fn peek(&self) -> &Token {
        self.tokens.get(self.pos).unwrap_or_else(|| &self.tokens[self.tokens.len() - 1])
    }

    fn peek_at(&self, offset: usize) -> Option<&Token> {
        self.tokens.get(self.pos + offset)
    }

    fn span(&self) -> Span {
        self.peek().span
    }

    fn err(&self, msg: impl Into<String>) -> VbaError {
        let s = self.span();
        VbaError::Parse { line: s.line, col: s.col, message: msg.into() }
    }

    fn bump(&mut self) -> Token {
        let tok = self.peek().clone();
        if tok.kind != TokenKind::Eof {
            self.pos += 1;
        }
        tok
    }

    fn at_eof(&self) -> bool {
        self.peek().kind == TokenKind::Eof
    }

    fn at_sep(&self) -> bool {
        matches!(self.peek().kind, TokenKind::Newline | TokenKind::Colon | TokenKind::Eof)
    }

    fn at_kw(&self, kw: Keyword) -> bool {
        self.peek().kind == TokenKind::Kw(kw)
    }

    fn at_ident_ci(&self, name: &str) -> bool {
        matches!(&self.peek().kind, TokenKind::Ident(s) if s.eq_ignore_ascii_case(name))
    }

    fn skip_seps(&mut self) {
        while matches!(self.peek().kind, TokenKind::Newline | TokenKind::Colon) {
            self.bump();
        }
    }

    fn expect_seps(&mut self) -> Result<(), VbaError> {
        if self.at_sep() {
            self.skip_seps();
            Ok(())
        } else {
            Err(self.err(format!("expected end of statement, found {:?}", self.peek().kind)))
        }
    }

    fn eat_kw(&mut self, kw: Keyword) -> bool {
        if self.at_kw(kw) {
            self.bump();
            true
        } else {
            false
        }
    }

    fn eat_ident_ci(&mut self, name: &str) -> bool {
        if self.at_ident_ci(name) {
            self.bump();
            true
        } else {
            false
        }
    }

    fn expect_kw(&mut self, kw: Keyword) -> Result<(), VbaError> {
        if self.eat_kw(kw) {
            Ok(())
        } else {
            Err(self.err(format!("expected `{kw:?}`, found {:?}", self.peek().kind)))
        }
    }

    fn expect_ident(&mut self) -> Result<String, VbaError> {
        match self.peek().kind.clone() {
            TokenKind::Ident(s) => {
                self.bump();
                Ok(s)
            }
            _ => Err(self.err(format!("expected identifier, found {:?}", self.peek().kind))),
        }
    }

    fn expect_member_name(&mut self) -> Result<String, VbaError> {
        match self.peek().kind.clone() {
            TokenKind::Ident(s) => {
                self.bump();
                Ok(s)
            }
            TokenKind::Kw(kw) => {
                self.bump();
                Ok(kw.as_str().to_string())
            }
            _ => Err(self.err(format!("expected member name, found {:?}", self.peek().kind))),
        }
    }

    fn skip_to_sep(&mut self) {
        while !self.at_sep() {
            self.bump();
        }
    }

    fn parse_module(&mut self) -> Result<ParsedModule, VbaError> {
        let mut module = ParsedModule {
            option_base: 0,
            option_explicit: false,
            vars: Vec::new(),
            consts: Vec::new(),
            enums: Vec::new(),
            procs: Vec::new(),
        };
        loop {
            self.skip_seps();
            if self.at_eof() {
                break;
            }
            if self.at_ident_ci("attribute") {
                self.skip_to_sep();
                continue;
            }
            if self.at_ident_ci("option") {
                self.parse_option(&mut module)?;
                continue;
            }
            self.parse_module_item(&mut module)?;
        }
        Ok(module)
    }

    fn parse_option(&mut self, module: &mut ParsedModule) -> Result<(), VbaError> {
        self.bump();
        if self.eat_ident_ci("explicit") {
            module.option_explicit = true;
        } else if self.eat_ident_ci("base") {
            if let TokenKind::Int(n) = self.peek().kind
                && (n == 0 || n == 1)
            {
                self.bump();
                module.option_base = n;
            } else {
                return Err(self.err("Option Base must be 0 or 1"));
            }
        } else {
            self.skip_to_sep();
        }
        self.expect_seps()
    }

    fn parse_module_item(&mut self, module: &mut ParsedModule) -> Result<(), VbaError> {
        let mut vis = Visibility::Public;
        if self.eat_kw(Keyword::Public) {
            vis = Visibility::Public;
        } else if self.eat_kw(Keyword::Private) {
            vis = Visibility::Private;
        } else if self.eat_kw(Keyword::Friend) {
            vis = Visibility::Public;
        }
        let _is_static = self.eat_kw(Keyword::Static);

        if self.eat_kw(Keyword::Sub) {
            module.procs.push(self.parse_proc(ProcKind::Sub, vis)?);
        } else if self.eat_kw(Keyword::Function) {
            module.procs.push(self.parse_proc(ProcKind::Function, vis)?);
        } else if self.eat_kw(Keyword::Dim) {
            module.vars.extend(self.parse_var_decls(vis)?);
            self.expect_seps()?;
        } else if self.eat_kw(Keyword::Const) {
            module.consts.extend(self.parse_const_decls(vis)?);
            self.expect_seps()?;
        } else if self.at_ident_ci("enum") {
            module.enums.push(self.parse_enum(vis)?);
        } else if self.at_ident_ci("declare") || self.at_ident_ci("type") {
            self.skip_block_or_line()?;
        } else if vis != Visibility::Public || matches!(self.peek().kind, TokenKind::Ident(_)) {
            module.vars.extend(self.parse_var_decls(vis)?);
            self.expect_seps()?;
        } else {
            return Err(self.err(format!("unexpected top-level token {:?}", self.peek().kind)));
        }
        Ok(())
    }

    fn parse_enum(&mut self, visibility: Visibility) -> Result<EnumDecl, VbaError> {
        self.bump(); // Enum
        let name = self.expect_ident()?;
        self.expect_seps()?;
        let mut members = Vec::new();
        loop {
            self.skip_seps();
            if self.at_eof() {
                return Err(self.err("unterminated Enum block"));
            }
            if self.at_kw(Keyword::End)
                && self.peek_at(1).is_some_and(|t| matches!(&t.kind, TokenKind::Ident(s) if s.eq_ignore_ascii_case("enum")))
            {
                self.bump();
                self.bump();
                self.expect_seps()?;
                break;
            }
            let member_name = self.expect_ident()?;
            let value = if self.peek().kind == TokenKind::Eq {
                self.bump();
                Some(self.parse_expr()?)
            } else {
                None
            };
            self.expect_seps()?;
            members.push(EnumMemberDecl { name: member_name, value });
        }
        Ok(EnumDecl { name, visibility, members })
    }

    fn skip_block_or_line(&mut self) -> Result<(), VbaError> {
        let is_block = self.at_ident_ci("type");
        self.skip_to_sep();
        self.skip_seps();
        if is_block {
            while !self.at_eof() {
                if self.eat_kw(Keyword::End) {
                    self.skip_to_sep();
                    self.skip_seps();
                    break;
                }
                self.skip_to_sep();
                self.skip_seps();
            }
        }
        Ok(())
    }

    fn parse_proc(&mut self, kind: ProcKind, visibility: Visibility) -> Result<ProcDecl, VbaError> {
        let span = self.span();
        let name = self.expect_ident()?;
        let params = if self.peek().kind == TokenKind::LParen { self.parse_params()? } else { Vec::new() };
        let return_type = if kind == ProcKind::Function && self.eat_kw(Keyword::As) { Some(self.parse_type_name()?) } else { None };
        self.expect_seps()?;
        let body = self.parse_block(&[BlockEnd::EndProc(kind)])?;
        self.expect_kw(Keyword::End)?;
        match kind {
            ProcKind::Sub => self.expect_kw(Keyword::Sub)?,
            ProcKind::Function => self.expect_kw(Keyword::Function)?,
        }
        self.expect_seps()?;
        Ok(ProcDecl { kind, visibility, name, params, return_type, body, span })
    }

    fn parse_params(&mut self) -> Result<Vec<ParamDecl>, VbaError> {
        self.bump();
        let mut params = Vec::new();
        while self.peek().kind != TokenKind::RParen {
            let is_param_array = self.eat_ident_ci("paramarray");
            let optional = !is_param_array && self.eat_kw(Keyword::Optional);
            let mode = if is_param_array || self.eat_kw(Keyword::ByVal) {
                PassMode::ByVal
            } else {
                let _ = self.eat_kw(Keyword::ByRef);
                PassMode::ByRef
            };
            let name = self.expect_ident()?;
            let is_array = if self.peek().kind == TokenKind::LParen {
                self.bump();
                if self.peek().kind != TokenKind::RParen {
                    return Err(self.err("expected `)` in array parameter"));
                }
                self.bump();
                true
            } else {
                is_param_array
            };
            let type_name = if self.eat_kw(Keyword::As) { Some(self.parse_type_name()?) } else { None };
            let default = if self.peek().kind == TokenKind::Eq {
                self.bump();
                Some(self.parse_expr()?)
            } else {
                None
            };
            params.push(ParamDecl { name, mode, optional, is_array, is_param_array, type_name, default });
            if self.peek().kind == TokenKind::Comma {
                if is_param_array {
                    return Err(self.err("ParamArray must be the last parameter"));
                }
                self.bump();
            } else {
                break;
            }
        }
        if self.peek().kind != TokenKind::RParen {
            return Err(self.err("expected `)` after parameter list"));
        }
        self.bump();
        Ok(params)
    }

    fn parse_type_name(&mut self) -> Result<String, VbaError> {
        let _ = self.eat_kw(Keyword::New);
        let mut ty = self.expect_member_name()?;
        while self.peek().kind == TokenKind::Dot {
            self.bump();
            ty.push('.');
            ty.push_str(&self.expect_member_name()?);
        }
        if self.peek().kind == TokenKind::Star {
            self.bump();
            let _ = self.parse_primary()?;
        }
        Ok(ty)
    }

    fn parse_var_decls(&mut self, visibility: Visibility) -> Result<Vec<VarDecl>, VbaError> {
        let mut out = Vec::new();
        loop {
            let name = self.expect_ident()?;
            let (bounds, is_dynamic_array) = if self.peek().kind == TokenKind::LParen {
                self.parse_array_bounds()?
            } else {
                (None, false)
            };
            let (is_new, type_name) = if self.eat_kw(Keyword::As) {
                let is_new = self.eat_kw(Keyword::New);
                (is_new, Some(self.parse_type_name()?))
            } else {
                (false, None)
            };
            out.push(VarDecl { name, visibility, bounds, is_dynamic_array, is_new, type_name });
            if self.peek().kind == TokenKind::Comma {
                self.bump();
            } else {
                break;
            }
        }
        Ok(out)
    }

    fn parse_array_bounds(&mut self) -> Result<ArrayBoundsResult, VbaError> {
        self.bump();
        if self.peek().kind == TokenKind::RParen {
            self.bump();
            return Ok((None, true));
        }
        let mut dims = Vec::new();
        loop {
            let first = self.parse_expr()?;
            if self.eat_kw(Keyword::To) {
                let upper = self.parse_expr()?;
                dims.push((Some(first), upper));
            } else {
                dims.push((None, first));
            }
            if self.peek().kind == TokenKind::Comma {
                self.bump();
            } else {
                break;
            }
        }
        if self.peek().kind != TokenKind::RParen {
            return Err(self.err("expected `)` after array bounds"));
        }
        self.bump();
        Ok((Some(dims), false))
    }

    fn parse_const_decls(&mut self, visibility: Visibility) -> Result<Vec<ConstDecl>, VbaError> {
        let mut out = Vec::new();
        loop {
            let name = self.expect_ident()?;
            if self.eat_kw(Keyword::As) {
                let _ = self.parse_type_name()?;
            }
            if self.peek().kind != TokenKind::Eq {
                return Err(self.err("expected `=` in Const declaration"));
            }
            self.bump();
            let value = self.parse_expr()?;
            out.push(ConstDecl { name, visibility, value });
            if self.peek().kind == TokenKind::Comma {
                self.bump();
            } else {
                break;
            }
        }
        Ok(out)
    }

    fn parse_block(&mut self, terminators: &[BlockEnd]) -> Result<Vec<Stmt>, VbaError> {
        let mut stmts = Vec::new();
        loop {
            self.skip_seps();
            if self.at_eof() || self.at_block_end(terminators) {
                break;
            }
            if self.at_ident_ci("attribute") && matches!(self.peek_at(1).map(|t| &t.kind), Some(TokenKind::Ident(_))) {
                self.skip_to_sep();
                continue;
            }
            stmts.push(self.parse_stmt()?);
        }
        Ok(stmts)
    }

    fn at_block_end(&self, terminators: &[BlockEnd]) -> bool {
        terminators.iter().any(|t| self.matches_block_end(*t))
    }

    fn matches_block_end(&self, end: BlockEnd) -> bool {
        match end {
            BlockEnd::EndProc(kind) => self.at_kw(Keyword::End) && self.peek_at(1).is_some_and(|t| t.kind == TokenKind::Kw(proc_kw(kind))),
            BlockEnd::EndIf => self.at_kw(Keyword::End) && self.peek_at(1).is_some_and(|t| t.kind == TokenKind::Kw(Keyword::If)),
            BlockEnd::ElseIf => self.at_kw(Keyword::ElseIf),
            BlockEnd::Else => self.at_kw(Keyword::Else),
            BlockEnd::Next => self.at_kw(Keyword::Next),
            BlockEnd::Loop => self.at_kw(Keyword::Loop),
            BlockEnd::Wend => self.at_kw(Keyword::Wend),
            BlockEnd::Case => self.at_kw(Keyword::Case),
            BlockEnd::EndSelect => self.at_kw(Keyword::End) && self.peek_at(1).is_some_and(|t| t.kind == TokenKind::Kw(Keyword::Select)),
            BlockEnd::EndWith => self.at_kw(Keyword::End) && self.peek_at(1).is_some_and(|t| t.kind == TokenKind::Kw(Keyword::With)),
        }
    }

    fn at_debug_print(&self) -> bool {
        self.at_ident_ci("debug")
            && matches!(self.peek_at(1).map(|t| &t.kind), Some(TokenKind::Dot))
            && matches!(self.peek_at(2).map(|t| &t.kind), Some(TokenKind::Ident(s)) if s.eq_ignore_ascii_case("print"))
    }

    fn parse_debug_print(&mut self, inline: bool) -> Result<Stmt, VbaError> {
        self.bump(); // Debug
        self.bump(); // .
        self.bump(); // Print
        let mut items = Vec::new();
        while !self.at_inline_stmt_end(inline) {
            if self.peek().kind == TokenKind::Semicolon {
                self.bump();
                items.push(PrintItem { expr: None, sep: PrintSep::Semi });
                continue;
            }
            if self.peek().kind == TokenKind::Comma {
                self.bump();
                items.push(PrintItem { expr: None, sep: PrintSep::Comma });
                continue;
            }
            let expr = self.parse_expr()?;
            let sep = if self.peek().kind == TokenKind::Semicolon {
                self.bump();
                PrintSep::Semi
            } else if self.peek().kind == TokenKind::Comma {
                self.bump();
                PrintSep::Comma
            } else {
                PrintSep::None
            };
            items.push(PrintItem { expr: Some(expr), sep });
            if sep == PrintSep::None {
                break;
            }
        }
        if !inline {
            self.expect_seps()?;
        }
        Ok(Stmt::DebugPrint(items))
    }

    fn parse_stmt(&mut self) -> Result<Stmt, VbaError> {
        if self.at_debug_print() {
            return self.parse_debug_print(false);
        }
        let tok = self.peek().kind.clone();
        match tok {
            TokenKind::Kw(Keyword::Dim) => {
                self.bump();
                let decls = self.parse_var_decls(Visibility::Private)?;
                self.expect_seps()?;
                Ok(Stmt::Dim(decls))
            }
            TokenKind::Kw(Keyword::ReDim) => self.parse_redim(),
            TokenKind::Kw(Keyword::Const) => {
                self.bump();
                let decls = self.parse_const_decls(Visibility::Private)?;
                self.expect_seps()?;
                Ok(Stmt::Const(decls))
            }
            TokenKind::Kw(Keyword::Set) => self.parse_set(),
            TokenKind::Kw(Keyword::Call) => self.parse_call_stmt(),
            TokenKind::Kw(Keyword::If) => self.parse_if(),
            TokenKind::Kw(Keyword::For) => self.parse_for(),
            TokenKind::Kw(Keyword::Do) => self.parse_do(),
            TokenKind::Kw(Keyword::While) => self.parse_while(),
            TokenKind::Kw(Keyword::Select) => self.parse_select(),
            TokenKind::Kw(Keyword::With) => self.parse_with(),
            TokenKind::Kw(Keyword::Exit) => self.parse_exit(),
            TokenKind::Kw(Keyword::On) => self.parse_on_error(),
            TokenKind::Kw(Keyword::GoTo) => {
                self.bump();
                let label = self.expect_label_name()?;
                self.expect_seps()?;
                Ok(Stmt::GoTo(label))
            }
            TokenKind::Ident(name) if name.eq_ignore_ascii_case("resume") => self.parse_resume(),
            TokenKind::Ident(name)
                if name.eq_ignore_ascii_case("open")
                    && !matches!(
                        self.peek_at(1).map(|t| &t.kind),
                        Some(TokenKind::Eq | TokenKind::Dot | TokenKind::Colon | TokenKind::Newline | TokenKind::Eof) | None
                    ) =>
            {
                self.parse_open_stmt()
            }
            TokenKind::Ident(name) if self.peek_at(1).is_some_and(|t| t.kind == TokenKind::Colon) => {
                self.bump();
                self.bump();
                Ok(Stmt::Label(name))
            }
            _ => self.parse_assign_or_call(false),
        }
    }

    fn parse_open_stmt(&mut self) -> Result<Stmt, VbaError> {
        self.bump();
        if self.peek().kind == TokenKind::LParen {
            let args = self.parse_paren_args()?;
            self.expect_seps()?;
            return Ok(Stmt::Call { callee: Expr::Ident("Open".into()), args });
        }
        let path = self.parse_expr()?;
        let mut args = vec![CallArg { name: None, value: Some(path) }];
        if self.at_kw(Keyword::For) {
            self.skip_to_sep();
        } else if self.peek().kind == TokenKind::Comma {
            self.bump();
            args.extend(self.parse_unparenthesized_args(false)?);
        }
        self.expect_seps()?;
        Ok(Stmt::Call { callee: Expr::Ident("Open".into()), args })
    }

    fn parse_redim(&mut self) -> Result<Stmt, VbaError> {
        self.bump();
        let preserve = self.eat_ident_ci("preserve");
        let decls = self.parse_var_decls(Visibility::Private)?;
        self.expect_seps()?;
        Ok(Stmt::ReDim { preserve, decls })
    }

    fn parse_set(&mut self) -> Result<Stmt, VbaError> {
        self.bump();
        let target = self.parse_postfix()?;
        if self.peek().kind != TokenKind::Eq {
            return Err(self.err("expected `=` in Set statement"));
        }
        self.bump();
        let value = self.parse_expr()?;
        self.expect_seps()?;
        Ok(Stmt::Assign { target, value, is_set: true })
    }

    fn parse_call_stmt(&mut self) -> Result<Stmt, VbaError> {
        self.bump();
        let expr = self.parse_postfix()?;
        self.expect_seps()?;
        match expr {
            Expr::CallOrIndex { callee, args } => Ok(Stmt::Call { callee: *callee, args }),
            other => Ok(Stmt::Call { callee: other, args: Vec::new() }),
        }
    }

    fn parse_assign_or_call(&mut self, inline: bool) -> Result<Stmt, VbaError> {
        let lhs = self.parse_postfix()?;
        if self.peek().kind == TokenKind::Eq {
            self.bump();
            let value = self.parse_expr()?;
            if !inline {
                self.expect_seps()?;
            }
            return Ok(Stmt::Assign { target: lhs, value, is_set: false });
        }
        let stmt = if self.at_inline_stmt_end(inline) {
            match lhs {
                Expr::CallOrIndex { callee, args } => Stmt::Call { callee: *callee, args },
                callee => Stmt::Call { callee, args: Vec::new() },
            }
        } else {
            let args = self.parse_unparenthesized_args(inline)?;
            Stmt::Call { callee: lhs, args }
        };
        if !inline {
            self.expect_seps()?;
        }
        Ok(stmt)
    }

    fn at_inline_stmt_end(&self, inline: bool) -> bool {
        self.at_sep() || (inline && self.at_kw(Keyword::Else))
    }

    fn parse_unparenthesized_args(&mut self, inline: bool) -> Result<Vec<CallArg>, VbaError> {
        let mut args = Vec::new();
        while !self.at_inline_stmt_end(inline) {
            if self.peek().kind == TokenKind::Comma {
                self.bump();
                args.push(CallArg { name: None, value: None });
                continue;
            }
            let arg = self.parse_one_call_arg()?;
            args.push(arg);
            if self.peek().kind == TokenKind::Comma {
                self.bump();
            } else {
                break;
            }
        }
        Ok(args)
    }

    fn parse_if(&mut self) -> Result<Stmt, VbaError> {
        self.bump();
        let cond = self.parse_expr()?;
        self.expect_kw(Keyword::Then)?;
        if self.peek().kind != TokenKind::Newline {
            return self.parse_single_line_if(cond);
        }
        self.skip_seps();
        let mut branches = Vec::new();
        let first_body = self.parse_block(&[BlockEnd::ElseIf, BlockEnd::Else, BlockEnd::EndIf])?;
        branches.push((cond, first_body));
        while self.eat_kw(Keyword::ElseIf) {
            let c = self.parse_expr()?;
            self.expect_kw(Keyword::Then)?;
            self.expect_seps()?;
            let body = self.parse_block(&[BlockEnd::ElseIf, BlockEnd::Else, BlockEnd::EndIf])?;
            branches.push((c, body));
        }
        let else_body = if self.eat_kw(Keyword::Else) {
            self.skip_seps();
            self.parse_block(&[BlockEnd::EndIf])?
        } else {
            Vec::new()
        };
        self.expect_kw(Keyword::End)?;
        self.expect_kw(Keyword::If)?;
        self.expect_seps()?;
        Ok(Stmt::If { branches, else_body })
    }

    fn parse_single_line_if(&mut self, cond: Expr) -> Result<Stmt, VbaError> {
        let then_body = self.parse_inline_stmts()?;
        let else_body = if self.eat_kw(Keyword::Else) { self.parse_inline_stmts()? } else { Vec::new() };
        self.expect_seps()?;
        Ok(Stmt::If { branches: vec![(cond, then_body)], else_body })
    }

    fn parse_inline_stmts(&mut self) -> Result<Vec<Stmt>, VbaError> {
        let mut out = Vec::new();
        loop {
            while self.peek().kind == TokenKind::Colon {
                self.bump();
            }
            if matches!(self.peek().kind, TokenKind::Newline | TokenKind::Eof | TokenKind::Kw(Keyword::Else)) {
                break;
            }
            let stmt = if self.at_debug_print() {
                self.parse_debug_print(true)?
            } else {
                match self.peek().kind {
                    TokenKind::Kw(Keyword::Exit) => self.parse_exit_inline()?,
                    TokenKind::Kw(Keyword::GoTo) => {
                        self.bump();
                        Stmt::GoTo(self.expect_label_name()?)
                    }
                    TokenKind::Kw(Keyword::Set) => {
                        self.bump();
                        let target = self.parse_postfix()?;
                        if self.peek().kind != TokenKind::Eq {
                            return Err(self.err("expected `=` in Set statement"));
                        }
                        self.bump();
                        Stmt::Assign { target, value: self.parse_expr()?, is_set: true }
                    }
                    TokenKind::Ident(ref name)
                        if name.eq_ignore_ascii_case("open")
                            && !matches!(
                                self.peek_at(1).map(|t| &t.kind),
                                Some(TokenKind::Eq | TokenKind::Dot | TokenKind::Colon | TokenKind::Newline | TokenKind::Eof) | None
                            ) =>
                    {
                        self.parse_open_stmt_inline()?
                    }
                    _ => self.parse_assign_or_call(true)?,
                }
            };
            out.push(stmt);
            if self.peek().kind == TokenKind::Colon {
                self.bump();
            } else {
                break;
            }
        }
        Ok(out)
    }

    fn parse_open_stmt_inline(&mut self) -> Result<Stmt, VbaError> {
        self.bump();
        if self.peek().kind == TokenKind::LParen {
            let args = self.parse_paren_args()?;
            return Ok(Stmt::Call { callee: Expr::Ident("Open".into()), args });
        }
        let path = self.parse_expr()?;
        let mut args = vec![CallArg { name: None, value: Some(path) }];
        if self.at_kw(Keyword::For) {
            while !self.at_inline_stmt_end(true) {
                self.bump();
            }
        } else if self.peek().kind == TokenKind::Comma {
            self.bump();
            args.extend(self.parse_unparenthesized_args(true)?);
        }
        Ok(Stmt::Call { callee: Expr::Ident("Open".into()), args })
    }

    fn parse_for(&mut self) -> Result<Stmt, VbaError> {
        self.bump();
        if self.eat_kw(Keyword::Each) {
            let var = self.expect_ident()?;
            self.expect_kw(Keyword::In)?;
            let iter = self.parse_expr()?;
            self.expect_seps()?;
            let body = self.parse_block(&[BlockEnd::Next])?;
            self.expect_kw(Keyword::Next)?;
            if matches!(self.peek().kind, TokenKind::Ident(_)) {
                self.bump();
            }
            self.expect_seps()?;
            return Ok(Stmt::ForEach { var, iter, body });
        }
        let var = self.expect_ident()?;
        if self.peek().kind != TokenKind::Eq {
            return Err(self.err("expected `=` in For loop"));
        }
        self.bump();
        let start = self.parse_expr()?;
        self.expect_kw(Keyword::To)?;
        let end = self.parse_expr()?;
        let step = if self.eat_kw(Keyword::Step) { Some(self.parse_expr()?) } else { None };
        self.expect_seps()?;
        let body = self.parse_block(&[BlockEnd::Next])?;
        self.expect_kw(Keyword::Next)?;
        if matches!(self.peek().kind, TokenKind::Ident(_)) {
            self.bump();
        }
        self.expect_seps()?;
        Ok(Stmt::For { var, start, end, step, body })
    }

    fn parse_do(&mut self) -> Result<Stmt, VbaError> {
        self.bump();
        let pre_cond = self.parse_loop_cond()?;
        self.expect_seps()?;
        let body = self.parse_block(&[BlockEnd::Loop])?;
        self.expect_kw(Keyword::Loop)?;
        let post_cond = if pre_cond.is_none() { self.parse_loop_cond()? } else { None };
        self.expect_seps()?;
        Ok(Stmt::Do { pre_cond, post_cond, body })
    }

    fn parse_loop_cond(&mut self) -> Result<Option<(bool, Expr)>, VbaError> {
        if self.eat_kw(Keyword::While) {
            Ok(Some((true, self.parse_expr()?)))
        } else if self.eat_kw(Keyword::Until) {
            Ok(Some((false, self.parse_expr()?)))
        } else {
            Ok(None)
        }
    }

    fn parse_while(&mut self) -> Result<Stmt, VbaError> {
        self.bump();
        let cond = self.parse_expr()?;
        self.expect_seps()?;
        let body = self.parse_block(&[BlockEnd::Wend])?;
        self.expect_kw(Keyword::Wend)?;
        self.expect_seps()?;
        Ok(Stmt::Do { pre_cond: Some((true, cond)), post_cond: None, body })
    }

    fn parse_select(&mut self) -> Result<Stmt, VbaError> {
        self.bump();
        self.expect_kw(Keyword::Case)?;
        let expr = self.parse_expr()?;
        self.expect_seps()?;
        self.skip_seps();
        let mut cases = Vec::new();
        let mut else_body = Vec::new();
        while self.eat_kw(Keyword::Case) {
            if self.eat_kw(Keyword::Else) {
                self.expect_seps()?;
                else_body = self.parse_block(&[BlockEnd::EndSelect])?;
                break;
            }
            let arms = self.parse_case_arms()?;
            self.expect_seps()?;
            let body = self.parse_block(&[BlockEnd::Case, BlockEnd::EndSelect])?;
            cases.push((arms, body));
        }
        self.expect_kw(Keyword::End)?;
        self.expect_kw(Keyword::Select)?;
        self.expect_seps()?;
        Ok(Stmt::Select { expr, cases, else_body })
    }

    fn parse_case_arms(&mut self) -> Result<Vec<CaseArm>, VbaError> {
        let mut arms = Vec::new();
        loop {
            if self.eat_kw(Keyword::Is) {
                let op = self.parse_cmp_op()?.ok_or_else(|| self.err("expected comparison operator after `Case Is`"))?;
                let val = self.parse_expr()?;
                arms.push(CaseArm::Is(op, val));
            } else {
                let lo = self.parse_expr()?;
                if self.eat_kw(Keyword::To) {
                    let hi = self.parse_expr()?;
                    arms.push(CaseArm::Range(lo, hi));
                } else {
                    arms.push(CaseArm::Value(lo));
                }
            }
            if self.peek().kind == TokenKind::Comma {
                self.bump();
            } else {
                break;
            }
        }
        Ok(arms)
    }

    fn parse_with(&mut self) -> Result<Stmt, VbaError> {
        self.bump();
        let expr = self.parse_expr()?;
        self.expect_seps()?;
        let body = self.parse_block(&[BlockEnd::EndWith])?;
        self.expect_kw(Keyword::End)?;
        self.expect_kw(Keyword::With)?;
        self.expect_seps()?;
        Ok(Stmt::With { expr, body })
    }

    fn parse_exit(&mut self) -> Result<Stmt, VbaError> {
        let stmt = self.parse_exit_inline()?;
        self.expect_seps()?;
        Ok(stmt)
    }

    fn parse_exit_inline(&mut self) -> Result<Stmt, VbaError> {
        self.bump();
        let kind = if self.eat_kw(Keyword::Sub) {
            ExitKind::Sub
        } else if self.eat_kw(Keyword::Function) {
            ExitKind::Function
        } else if self.eat_kw(Keyword::For) {
            ExitKind::For
        } else if self.eat_kw(Keyword::Do) {
            ExitKind::Do
        } else {
            return Err(self.err("expected Sub, Function, For, or Do after Exit"));
        };
        Ok(Stmt::Exit(kind))
    }

    fn parse_on_error(&mut self) -> Result<Stmt, VbaError> {
        self.bump();
        if !self.eat_ident_ci("error") {
            return Err(self.err("expected `Error` after `On`"));
        }
        let action = if self.eat_ident_ci("resume") {
            self.expect_kw(Keyword::Next)?;
            ErrorAction::ResumeNext
        } else if self.eat_kw(Keyword::GoTo) {
            if self.peek().kind == TokenKind::Int(0) {
                self.bump();
                ErrorAction::Reset
            } else {
                ErrorAction::GoToLabel(self.expect_label_name()?)
            }
        } else {
            return Err(self.err("expected `Resume Next` or `GoTo` after `On Error`"));
        };
        self.expect_seps()?;
        Ok(Stmt::OnError(action))
    }

    fn parse_resume(&mut self) -> Result<Stmt, VbaError> {
        self.bump();
        let target = if self.eat_kw(Keyword::Next) {
            ResumeTarget::Next
        } else if self.at_sep() || self.peek().kind == TokenKind::Int(0) {
            if self.peek().kind == TokenKind::Int(0) {
                self.bump();
            }
            ResumeTarget::Retry
        } else {
            ResumeTarget::Label(self.expect_label_name()?)
        };
        self.expect_seps()?;
        Ok(Stmt::Resume(target))
    }

    fn expect_label_name(&mut self) -> Result<String, VbaError> {
        match self.peek().kind.clone() {
            TokenKind::Ident(s) => {
                self.bump();
                Ok(s)
            }
            TokenKind::Int(n) => {
                self.bump();
                Ok(n.to_string())
            }
            _ => Err(self.err("expected label name")),
        }
    }

    // ---- Expressions (full MS-VBAL precedence) ----

    pub fn parse_expr(&mut self) -> Result<Expr, VbaError> {
        self.parse_imp()
    }

    fn parse_imp(&mut self) -> Result<Expr, VbaError> {
        let mut lhs = self.parse_eqv()?;
        while self.eat_kw(Keyword::Imp) {
            let rhs = self.parse_eqv()?;
            lhs = Expr::Binary { op: BinaryOp::Imp, lhs: Box::new(lhs), rhs: Box::new(rhs) };
        }
        Ok(lhs)
    }

    fn parse_eqv(&mut self) -> Result<Expr, VbaError> {
        let mut lhs = self.parse_xor()?;
        while self.eat_kw(Keyword::Eqv) {
            let rhs = self.parse_xor()?;
            lhs = Expr::Binary { op: BinaryOp::Eqv, lhs: Box::new(lhs), rhs: Box::new(rhs) };
        }
        Ok(lhs)
    }

    fn parse_xor(&mut self) -> Result<Expr, VbaError> {
        let mut lhs = self.parse_or()?;
        while self.eat_kw(Keyword::Xor) {
            let rhs = self.parse_or()?;
            lhs = Expr::Binary { op: BinaryOp::Xor, lhs: Box::new(lhs), rhs: Box::new(rhs) };
        }
        Ok(lhs)
    }

    fn parse_or(&mut self) -> Result<Expr, VbaError> {
        let mut lhs = self.parse_and()?;
        while self.eat_kw(Keyword::Or) {
            let rhs = self.parse_and()?;
            lhs = Expr::Binary { op: BinaryOp::Or, lhs: Box::new(lhs), rhs: Box::new(rhs) };
        }
        Ok(lhs)
    }

    fn parse_and(&mut self) -> Result<Expr, VbaError> {
        let mut lhs = self.parse_not()?;
        while self.eat_kw(Keyword::And) {
            let rhs = self.parse_not()?;
            lhs = Expr::Binary { op: BinaryOp::And, lhs: Box::new(lhs), rhs: Box::new(rhs) };
        }
        Ok(lhs)
    }

    fn parse_not(&mut self) -> Result<Expr, VbaError> {
        if self.eat_kw(Keyword::Not) {
            Ok(Expr::Unary { op: UnaryOp::Not, expr: Box::new(self.parse_not()?) })
        } else {
            self.parse_cmp()
        }
    }

    fn parse_cmp(&mut self) -> Result<Expr, VbaError> {
        let mut lhs = self.parse_concat()?;
        loop {
            if self.eat_kw(Keyword::Is) {
                let rhs = self.parse_concat()?;
                lhs = Expr::Binary { op: BinaryOp::Is, lhs: Box::new(lhs), rhs: Box::new(rhs) };
            } else if let Some(op) = self.parse_cmp_op()? {
                let rhs = self.parse_concat()?;
                lhs = Expr::Binary { op: BinaryOp::Cmp(op), lhs: Box::new(lhs), rhs: Box::new(rhs) };
            } else {
                break;
            }
        }
        Ok(lhs)
    }

    fn parse_cmp_op(&mut self) -> Result<Option<CmpOp>, VbaError> {
        let op = match self.peek().kind {
            TokenKind::Eq => CmpOp::Eq,
            TokenKind::Ne => CmpOp::Ne,
            TokenKind::Lt => CmpOp::Lt,
            TokenKind::Le => CmpOp::Le,
            TokenKind::Gt => CmpOp::Gt,
            TokenKind::Ge => CmpOp::Ge,
            _ => return Ok(None),
        };
        self.bump();
        Ok(Some(op))
    }

    fn parse_concat(&mut self) -> Result<Expr, VbaError> {
        let mut lhs = self.parse_add_sub()?;
        while self.peek().kind == TokenKind::Amp {
            self.bump();
            let rhs = self.parse_add_sub()?;
            lhs = Expr::Binary { op: BinaryOp::Concat, lhs: Box::new(lhs), rhs: Box::new(rhs) };
        }
        Ok(lhs)
    }

    fn parse_add_sub(&mut self) -> Result<Expr, VbaError> {
        let mut lhs = self.parse_mod()?;
        loop {
            let op = match self.peek().kind {
                TokenKind::Plus => BinaryOp::Add,
                TokenKind::Minus => BinaryOp::Sub,
                _ => break,
            };
            self.bump();
            let rhs = self.parse_mod()?;
            lhs = Expr::Binary { op, lhs: Box::new(lhs), rhs: Box::new(rhs) };
        }
        Ok(lhs)
    }

    fn parse_mod(&mut self) -> Result<Expr, VbaError> {
        let mut lhs = self.parse_int_div()?;
        while self.eat_kw(Keyword::Mod) {
            let rhs = self.parse_int_div()?;
            lhs = Expr::Binary { op: BinaryOp::Mod, lhs: Box::new(lhs), rhs: Box::new(rhs) };
        }
        Ok(lhs)
    }

    fn parse_int_div(&mut self) -> Result<Expr, VbaError> {
        let mut lhs = self.parse_mul_div()?;
        while self.peek().kind == TokenKind::Backslash {
            self.bump();
            let rhs = self.parse_mul_div()?;
            lhs = Expr::Binary { op: BinaryOp::IntDiv, lhs: Box::new(lhs), rhs: Box::new(rhs) };
        }
        Ok(lhs)
    }

    fn parse_mul_div(&mut self) -> Result<Expr, VbaError> {
        let mut lhs = self.parse_unary()?;
        loop {
            let op = match self.peek().kind {
                TokenKind::Star => BinaryOp::Mul,
                TokenKind::Slash => BinaryOp::Div,
                _ => break,
            };
            self.bump();
            let rhs = self.parse_unary()?;
            lhs = Expr::Binary { op, lhs: Box::new(lhs), rhs: Box::new(rhs) };
        }
        Ok(lhs)
    }

    fn parse_unary(&mut self) -> Result<Expr, VbaError> {
        match self.peek().kind {
            TokenKind::Minus => {
                self.bump();
                Ok(Expr::Unary { op: UnaryOp::Neg, expr: Box::new(self.parse_unary()?) })
            }
            TokenKind::Plus => {
                self.bump();
                Ok(Expr::Unary { op: UnaryOp::Pos, expr: Box::new(self.parse_unary()?) })
            }
            _ => self.parse_pow(),
        }
    }

    fn parse_pow(&mut self) -> Result<Expr, VbaError> {
        let lhs = self.parse_postfix()?;
        if self.peek().kind == TokenKind::Caret {
            self.bump();
            let rhs = self.parse_unary()?;
            Ok(Expr::Binary { op: BinaryOp::Pow, lhs: Box::new(lhs), rhs: Box::new(rhs) })
        } else {
            Ok(lhs)
        }
    }

    fn parse_postfix(&mut self) -> Result<Expr, VbaError> {
        let mut expr = self.parse_primary()?;
        loop {
            match self.peek().kind {
                TokenKind::Dot => {
                    self.bump();
                    let member = self.expect_member_name()?;
                    expr = Expr::Member { object: Box::new(expr), member };
                }
                TokenKind::LParen => {
                    let args = self.parse_paren_args()?;
                    expr = Expr::CallOrIndex { callee: Box::new(expr), args };
                }
                _ => break,
            }
        }
        Ok(expr)
    }

    fn parse_paren_args(&mut self) -> Result<Vec<CallArg>, VbaError> {
        self.bump();
        let mut args = Vec::new();
        while self.peek().kind != TokenKind::RParen {
            if self.peek().kind == TokenKind::Comma {
                self.bump();
                args.push(CallArg { name: None, value: None });
                continue;
            }
            args.push(self.parse_one_call_arg()?);
            if self.peek().kind == TokenKind::Comma {
                self.bump();
                if self.peek().kind == TokenKind::RParen {
                    args.push(CallArg { name: None, value: None });
                }
            } else {
                break;
            }
        }
        if self.peek().kind != TokenKind::RParen {
            return Err(self.err("expected `)` after argument list"));
        }
        self.bump();
        Ok(args)
    }

    fn parse_one_call_arg(&mut self) -> Result<CallArg, VbaError> {
        if let TokenKind::Ident(name) = self.peek().kind.clone()
            && self.peek_at(1).is_some_and(|t| t.kind == TokenKind::ColonEq)
        {
            self.bump();
            self.bump();
            return Ok(CallArg { name: Some(name), value: Some(self.parse_expr()?) });
        }
        Ok(CallArg { name: None, value: Some(self.parse_expr()?) })
    }

    fn parse_class_name(&mut self) -> Result<String, VbaError> {
        let mut name = self.expect_member_name()?;
        while self.peek().kind == TokenKind::Dot {
            self.bump();
            name.push('.');
            name.push_str(&self.expect_member_name()?);
        }
        Ok(name)
    }

    fn parse_primary(&mut self) -> Result<Expr, VbaError> {
        let tok = self.peek().kind.clone();
        match tok {
            TokenKind::Int(n) => {
                self.bump();
                Ok(Expr::Int(n))
            }
            TokenKind::Float(f) => {
                self.bump();
                Ok(Expr::Double(f))
            }
            TokenKind::Str(s) => {
                self.bump();
                Ok(Expr::Str(s))
            }
            TokenKind::Date(d) => {
                self.bump();
                Ok(Expr::Date(d))
            }
            TokenKind::Kw(Keyword::True) => {
                self.bump();
                Ok(Expr::Bool(true))
            }
            TokenKind::Kw(Keyword::False) => {
                self.bump();
                Ok(Expr::Bool(false))
            }
            TokenKind::Kw(Keyword::Empty) => {
                self.bump();
                Ok(Expr::Empty)
            }
            TokenKind::Kw(Keyword::Null) => {
                self.bump();
                Ok(Expr::Null)
            }
            TokenKind::Kw(Keyword::Nothing) => {
                self.bump();
                Ok(Expr::Nothing)
            }
            TokenKind::Kw(Keyword::New) => {
                self.bump();
                Ok(Expr::New(self.parse_class_name()?))
            }
            TokenKind::Ident(s) => {
                self.bump();
                Ok(Expr::Ident(s))
            }
            TokenKind::Dot => {
                self.bump();
                Ok(Expr::WithMember(self.expect_member_name()?))
            }
            TokenKind::LParen => {
                self.bump();
                let inner = self.parse_expr()?;
                if self.peek().kind != TokenKind::RParen {
                    return Err(self.err("expected `)`"));
                }
                self.bump();
                Ok(Expr::Paren(Box::new(inner)))
            }
            other => Err(self.err(format!("unexpected token in expression: {other:?}"))),
        }
    }
}

#[derive(Clone, Copy)]
enum BlockEnd {
    EndProc(ProcKind),
    EndIf,
    ElseIf,
    Else,
    Next,
    Loop,
    Wend,
    Case,
    EndSelect,
    EndWith,
}

fn proc_kw(kind: ProcKind) -> Keyword {
    match kind {
        ProcKind::Sub => Keyword::Sub,
        ProcKind::Function => Keyword::Function,
    }
}

#[cfg(test)]
mod tests {
    use super::parse_module;
    use crate::ast::{ProcKind, Stmt};

    #[test]
    fn parses_real_module_with_attributes_and_control_flow() -> Result<(), Box<dyn std::error::Error>> {
        let src = r#"
Attribute VB_Name = "Module1"
Option Explicit

Public Function Calc(ByVal x As Double, Optional ByRef y As Double = 1) As Double
    Dim i As Long
    If x < 0 Then Exit Function
    Select Case x
        Case 1 To 5
            y = y + 10
        Case Is > 5
            y = y + 20
        Case Else
            y = y + 1
    End Select
    For i = 1 To 3 Step 1
        y = y + i
    Next i
    Calc = y
End Function
"#;
        let m = parse_module(src)?;
        assert!(m.option_explicit);
        assert_eq!(m.procs.len(), 1);
        let p = &m.procs[0];
        assert_eq!(p.kind, ProcKind::Function);
        assert_eq!(p.params.len(), 2);
        assert!(matches!(p.body[1], Stmt::If { .. }));
        assert!(matches!(p.body[2], Stmt::Select { .. }));
        assert!(matches!(p.body[3], Stmt::For { .. }));
        Ok(())
    }

    #[test]
    fn skips_procedure_body_attributes_and_parses_enum_paramarray_debug_print() -> Result<(), Box<dyn std::error::Error>> {
        let src = r#"
Attribute VB_Name = "Module1"
Public Enum Status
    Pending
    Active = 10
    Closed
End Enum

Sub Macro1(ByVal label As String, ParamArray items() As Variant)
Attribute Macro1.VB_ProcData.VB_Invoke_Func = " \n14"
    Debug.Print "x="; label, items(0)
End Sub
"#;
        let m = parse_module(src)?;
        assert_eq!(m.enums.len(), 1);
        assert_eq!(m.enums[0].name, "Status");
        assert_eq!(m.enums[0].members.len(), 3);
        assert_eq!(m.procs.len(), 1);
        let p = &m.procs[0];
        assert_eq!(p.params.len(), 2);
        assert!(p.params[1].is_param_array);
        assert!(p.params[1].is_array);
        assert_eq!(p.body.len(), 1);
        assert!(matches!(p.body[0], Stmt::DebugPrint(_)));
        Ok(())
    }
}
