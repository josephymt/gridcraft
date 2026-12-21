//! Case-insensitive VBA lexer supporting line continuations, comments, date/hex/octal literals,
//! and statement separators.

use crate::error::VbaError;
use crate::variant::parse_vba_date;

/// Source position (1-based line and column).
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct Span {
    pub line: usize,
    pub col: usize,
}

/// Core VBA keywords. Contextual words (`String`, `Date`, `Text`, `Binary`, `Explicit`, `Base`,
/// `Compare`, `Preserve`, `Option`, `Attribute`, `Error`, `Resume`) are kept as identifiers unless
/// unambiguously structural so built-in functions like `String()` / `Date` work naturally.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Keyword {
    Sub,
    Function,
    End,
    Exit,
    Dim,
    ReDim,
    Const,
    Public,
    Private,
    Friend,
    Static,
    ByVal,
    ByRef,
    Optional,
    As,
    Set,
    Call,
    If,
    Then,
    ElseIf,
    Else,
    For,
    To,
    Step,
    Each,
    In,
    Next,
    Do,
    While,
    Until,
    Loop,
    Wend,
    Select,
    Case,
    With,
    On,
    GoTo,
    Not,
    And,
    Or,
    Xor,
    Eqv,
    Imp,
    Mod,
    Is,
    True,
    False,
    Empty,
    Null,
    Nothing,
    New,
}

impl Keyword {
    pub fn parse(ident: &str) -> Option<Self> {
        match ident.to_ascii_lowercase().as_str() {
            "sub" => Some(Self::Sub),
            "function" => Some(Self::Function),
            "end" => Some(Self::End),
            "exit" => Some(Self::Exit),
            "dim" => Some(Self::Dim),
            "redim" => Some(Self::ReDim),
            "const" => Some(Self::Const),
            "public" => Some(Self::Public),
            "private" => Some(Self::Private),
            "friend" => Some(Self::Friend),
            "static" => Some(Self::Static),
            "byval" => Some(Self::ByVal),
            "byref" => Some(Self::ByRef),
            "optional" => Some(Self::Optional),
            "as" => Some(Self::As),
            "set" => Some(Self::Set),
            "call" => Some(Self::Call),
            "if" => Some(Self::If),
            "then" => Some(Self::Then),
            "elseif" => Some(Self::ElseIf),
            "else" => Some(Self::Else),
            "for" => Some(Self::For),
            "to" => Some(Self::To),
            "step" => Some(Self::Step),
            "each" => Some(Self::Each),
            "in" => Some(Self::In),
            "next" => Some(Self::Next),
            "do" => Some(Self::Do),
            "while" => Some(Self::While),
            "until" => Some(Self::Until),
            "loop" => Some(Self::Loop),
            "wend" => Some(Self::Wend),
            "select" => Some(Self::Select),
            "case" => Some(Self::Case),
            "with" => Some(Self::With),
            "on" => Some(Self::On),
            "goto" => Some(Self::GoTo),
            "not" => Some(Self::Not),
            "and" => Some(Self::And),
            "or" => Some(Self::Or),
            "xor" => Some(Self::Xor),
            "eqv" => Some(Self::Eqv),
            "imp" => Some(Self::Imp),
            "mod" => Some(Self::Mod),
            "is" => Some(Self::Is),
            "true" => Some(Self::True),
            "false" => Some(Self::False),
            "empty" => Some(Self::Empty),
            "null" => Some(Self::Null),
            "nothing" => Some(Self::Nothing),
            "new" => Some(Self::New),
            _ => None,
        }
    }

    /// Canonical identifier text for a keyword when used as an object member name (e.g. `.End`).
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Sub => "Sub",
            Self::Function => "Function",
            Self::End => "End",
            Self::Exit => "Exit",
            Self::Dim => "Dim",
            Self::ReDim => "ReDim",
            Self::Const => "Const",
            Self::Public => "Public",
            Self::Private => "Private",
            Self::Friend => "Friend",
            Self::Static => "Static",
            Self::ByVal => "ByVal",
            Self::ByRef => "ByRef",
            Self::Optional => "Optional",
            Self::As => "As",
            Self::Set => "Set",
            Self::Call => "Call",
            Self::If => "If",
            Self::Then => "Then",
            Self::ElseIf => "ElseIf",
            Self::Else => "Else",
            Self::For => "For",
            Self::To => "To",
            Self::Step => "Step",
            Self::Each => "Each",
            Self::In => "In",
            Self::Next => "Next",
            Self::Do => "Do",
            Self::While => "While",
            Self::Until => "Until",
            Self::Loop => "Loop",
            Self::Wend => "Wend",
            Self::Select => "Select",
            Self::Case => "Case",
            Self::With => "With",
            Self::On => "On",
            Self::GoTo => "GoTo",
            Self::Not => "Not",
            Self::And => "And",
            Self::Or => "Or",
            Self::Xor => "Xor",
            Self::Eqv => "Eqv",
            Self::Imp => "Imp",
            Self::Mod => "Mod",
            Self::Is => "Is",
            Self::True => "True",
            Self::False => "False",
            Self::Empty => "Empty",
            Self::Null => "Null",
            Self::Nothing => "Nothing",
            Self::New => "New",
        }
    }
}

#[derive(Clone, Debug, PartialEq)]
pub enum TokenKind {
    Ident(String),
    Kw(Keyword),
    Int(i64),
    Float(f64),
    Str(String),
    Date(f64),
    LParen,
    RParen,
    Comma,
    Semicolon,
    Dot,
    Colon,
    ColonEq,
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
    Plus,
    Minus,
    Star,
    Slash,
    Backslash,
    Caret,
    Amp,
    Hash,
    Newline,
    Eof,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Token {
    pub kind: TokenKind,
    pub span: Span,
}

/// Tokenizes VBA source text into a sequence of [`Token`]s ending in [`TokenKind::Eof`].
pub fn tokenize(source: &str) -> Result<Vec<Token>, VbaError> {
    let mut lx = Lexer::new(source);
    let mut out = Vec::new();
    loop {
        let tok = lx.next_token()?;
        let is_eof = tok.kind == TokenKind::Eof;
        out.push(tok);
        if is_eof {
            break;
        }
    }
    Ok(out)
}

struct Lexer<'a> {
    bytes: &'a [u8],
    src: &'a str,
    pos: usize,
    line: usize,
    col: usize,
    at_stmt_start: bool,
}

impl<'a> Lexer<'a> {
    fn new(src: &'a str) -> Self {
        Self { bytes: src.as_bytes(), src, pos: 0, line: 1, col: 1, at_stmt_start: true }
    }

    fn span(&self) -> Span {
        Span { line: self.line, col: self.col }
    }

    fn peek(&self) -> Option<u8> {
        self.bytes.get(self.pos).copied()
    }

    fn peek_at(&self, offset: usize) -> Option<u8> {
        self.bytes.get(self.pos + offset).copied()
    }

    fn advance_byte(&mut self) -> Option<u8> {
        let b = self.bytes.get(self.pos).copied()?;
        self.pos += 1;
        if b == b'\n' {
            self.line += 1;
            self.col = 1;
        } else {
            self.col += 1;
        }
        Some(b)
    }

    fn skip_to_eol(&mut self) {
        while let Some(b) = self.peek() {
            if b == b'\n' {
                break;
            }
            self.advance_byte();
        }
    }

    fn skip_ws_and_continuations(&mut self) -> Result<(), VbaError> {
        loop {
            while let Some(b) = self.peek() {
                if matches!(b, b' ' | b'\t' | b'\r') {
                    self.advance_byte();
                } else {
                    break;
                }
            }
            if self.peek() == Some(b'\'') {
                self.skip_to_eol();
                break;
            }
            if self.peek() == Some(b'_') && is_line_continuation(&self.bytes[self.pos + 1..]) {
                self.advance_byte();
                while let Some(b) = self.peek() {
                    self.advance_byte();
                    if b == b'\n' {
                        break;
                    }
                }
                continue;
            }
            break;
        }
        Ok(())
    }

    fn next_token(&mut self) -> Result<Token, VbaError> {
        self.skip_ws_and_continuations()?;
        let span = self.span();
        let Some(b) = self.peek() else {
            return Ok(Token { kind: TokenKind::Eof, span });
        };
        if b == b'\n' {
            self.advance_byte();
            self.at_stmt_start = true;
            return Ok(Token { kind: TokenKind::Newline, span });
        }
        if b == b'"' {
            self.at_stmt_start = false;
            return self.lex_string(span);
        }
        if b == b'#' {
            self.at_stmt_start = false;
            return self.lex_date(span);
        }
        if b == b'&' && matches!(self.peek_at(1), Some(b'H' | b'h' | b'O' | b'o')) {
            self.at_stmt_start = false;
            return self.lex_radix(span);
        }
        if b.is_ascii_digit() || (b == b'.' && self.peek_at(1).is_some_and(|n| n.is_ascii_digit())) {
            self.at_stmt_start = false;
            return self.lex_number(span);
        }
        if is_ident_start(b) {
            return self.lex_ident_or_rem(span);
        }
        self.lex_symbol(span, b)
    }

    fn lex_symbol(&mut self, span: Span, b: u8) -> Result<Token, VbaError> {
        self.advance_byte();
        let kind = match b {
            b'(' => TokenKind::LParen,
            b')' => TokenKind::RParen,
            b',' => TokenKind::Comma,
            b';' => TokenKind::Semicolon,
            b'.' => TokenKind::Dot,
            b'+' => TokenKind::Plus,
            b'-' => TokenKind::Minus,
            b'*' => TokenKind::Star,
            b'/' => TokenKind::Slash,
            b'\\' => TokenKind::Backslash,
            b'^' => TokenKind::Caret,
            b'&' => TokenKind::Amp,
            b'=' => TokenKind::Eq,
            b':' if self.peek() == Some(b'=') => {
                self.advance_byte();
                TokenKind::ColonEq
            }
            b':' => {
                self.at_stmt_start = true;
                return Ok(Token { kind: TokenKind::Colon, span });
            }
            b'<' if self.peek() == Some(b'>') => {
                self.advance_byte();
                TokenKind::Ne
            }
            b'<' if self.peek() == Some(b'=') => {
                self.advance_byte();
                TokenKind::Le
            }
            b'<' => TokenKind::Lt,
            b'>' if self.peek() == Some(b'=') => {
                self.advance_byte();
                TokenKind::Ge
            }
            b'>' => TokenKind::Gt,
            other => {
                return Err(VbaError::Lex {
                    line: span.line,
                    col: span.col,
                    message: format!("unexpected character `{}`", char::from(other)),
                });
            }
        };
        self.at_stmt_start = false;
        Ok(Token { kind, span })
    }

    fn lex_string(&mut self, span: Span) -> Result<Token, VbaError> {
        self.advance_byte();
        let mut s = String::new();
        while self.pos < self.bytes.len() {
            let ch = self.current_char()?;
            if ch == '\n' || ch == '\r' {
                return Err(VbaError::Lex { line: span.line, col: span.col, message: "unterminated string literal".into() });
            }
            self.advance_char(ch);
            if ch == '"' {
                if self.peek() == Some(b'"') {
                    self.advance_byte();
                    s.push('"');
                } else {
                    return Ok(Token { kind: TokenKind::Str(s), span });
                }
            } else {
                s.push(ch);
            }
        }
        Err(VbaError::Lex { line: span.line, col: span.col, message: "unterminated string literal".into() })
    }

    fn lex_date(&mut self, span: Span) -> Result<Token, VbaError> {
        self.advance_byte();
        let start = self.pos;
        let mut scan = start;
        let mut has_closing = false;
        while let Some(&b) = self.bytes.get(scan) {
            if b == b'#' {
                has_closing = true;
                break;
            }
            if b == b'\n' || b == b'\r' {
                break;
            }
            scan += 1;
        }
        if !has_closing && self.peek().is_some_and(|b| b.is_ascii_digit() || is_ident_start(b)) {
            return Ok(Token { kind: TokenKind::Hash, span });
        }
        while let Some(b) = self.peek() {
            if b == b'#' {
                let raw = &self.src[start..self.pos];
                self.advance_byte();
                let serial = parse_vba_date(raw)
                    .ok_or_else(|| VbaError::Lex { line: span.line, col: span.col, message: format!("invalid date literal `#{raw}#`") })?;
                return Ok(Token { kind: TokenKind::Date(serial), span });
            }
            if b == b'\n' || b == b'\r' {
                break;
            }
            self.advance_byte();
        }
        Err(VbaError::Lex { line: span.line, col: span.col, message: "unterminated date literal".into() })
    }

    fn lex_radix(&mut self, span: Span) -> Result<Token, VbaError> {
        self.advance_byte();
        let radix_char = self.advance_byte().unwrap_or(b'H');
        let radix = if radix_char.eq_ignore_ascii_case(&b'H') { 16 } else { 8 };
        let start = self.pos;
        while let Some(b) = self.peek() {
            if (radix == 16 && b.is_ascii_hexdigit()) || (radix == 8 && (b'0'..=b'7').contains(&b)) {
                self.advance_byte();
            } else {
                break;
            }
        }
        let digits = &self.src[start..self.pos];
        if digits.is_empty() {
            return Err(VbaError::Lex { line: span.line, col: span.col, message: "empty hex/octal literal".into() });
        }
        if matches!(self.peek(), Some(b'&' | b'%')) {
            self.advance_byte();
        }
        let val = i64::from_str_radix(digits, radix)
            .map_err(|_| VbaError::Lex { line: span.line, col: span.col, message: format!("invalid radix literal `{digits}`") })?;
        Ok(Token { kind: TokenKind::Int(val), span })
    }

    fn lex_number(&mut self, span: Span) -> Result<Token, VbaError> {
        let start = self.pos;
        let mut is_float = false;
        while let Some(b) = self.peek() {
            if b.is_ascii_digit() {
                self.advance_byte();
            } else {
                break;
            }
        }
        if self.peek() == Some(b'.')
            && (self.pos == start || self.peek_at(1).is_some_and(|b| b.is_ascii_digit()))
        {
            is_float = true;
            self.advance_byte();
            while let Some(b) = self.peek() {
                if b.is_ascii_digit() {
                    self.advance_byte();
                } else {
                    break;
                }
            }
        }
        if matches!(self.peek(), Some(b'e' | b'E')) {
            is_float = true;
            self.advance_byte();
            if matches!(self.peek(), Some(b'+' | b'-')) {
                self.advance_byte();
            }
            let exp_start = self.pos;
            while let Some(b) = self.peek() {
                if b.is_ascii_digit() {
                    self.advance_byte();
                } else {
                    break;
                }
            }
            if self.pos == exp_start {
                return Err(VbaError::Lex { line: span.line, col: span.col, message: "malformed exponent".into() });
            }
        }
        let text = &self.src[start..self.pos];
        let mut force_float = false;
        if let Some(suf) = self.peek().filter(|b| matches!(b, b'%' | b'&' | b'!' | b'#' | b'@')) {
            if matches!(suf, b'!' | b'#') {
                force_float = true;
            }
            self.advance_byte();
        }
        if !is_float && !force_float && let Ok(i) = text.parse::<i64>() {
            return Ok(Token { kind: TokenKind::Int(i), span });
        }
        let f = text
            .parse::<f64>()
            .map_err(|_| VbaError::Lex { line: span.line, col: span.col, message: format!("invalid number `{text}`") })?;
        Ok(Token { kind: TokenKind::Float(f), span })
    }

    fn lex_ident_or_rem(&mut self, span: Span) -> Result<Token, VbaError> {
        let start = self.pos;
        while self.pos < self.bytes.len() {
            let b = self.bytes[self.pos];
            if is_ident_continue(b) {
                self.advance_byte();
            } else {
                break;
            }
        }
        let raw = &self.src[start..self.pos];
        if self.at_stmt_start && raw.eq_ignore_ascii_case("rem") && self.peek().is_none_or(|b| matches!(b, b' ' | b'\t' | b'\r' | b'\n' | b':')) {
            self.skip_to_eol();
            return self.next_token();
        }
        self.at_stmt_start = false;
        if matches!(self.peek(), Some(b'$' | b'%' | b'!' | b'#' | b'@')) {
            self.advance_byte();
        }
        let kind = match Keyword::parse(raw) {
            Some(kw) => TokenKind::Kw(kw),
            None => TokenKind::Ident(raw.to_string()),
        };
        Ok(Token { kind, span })
    }

    fn current_char(&self) -> Result<char, VbaError> {
        self.src[self.pos..].chars().next().ok_or_else(|| VbaError::Lex {
            line: self.line,
            col: self.col,
            message: "unexpected end of UTF-8 input".into(),
        })
    }

    fn advance_char(&mut self, ch: char) {
        self.pos += ch.len_utf8();
        if ch == '\n' {
            self.line += 1;
            self.col = 1;
        } else {
            self.col += 1;
        }
    }
}

fn is_ident_start(b: u8) -> bool {
    b.is_ascii_alphabetic() || b == b'_' || b >= 0x80
}

fn is_ident_continue(b: u8) -> bool {
    b.is_ascii_alphanumeric() || b == b'_' || b >= 0x80
}

fn is_line_continuation(rest: &[u8]) -> bool {
    for &b in rest {
        if matches!(b, b' ' | b'\t' | b'\r') {
            continue;
        }
        return b == b'\n';
    }
    false
}

#[cfg(test)]
mod tests {
    use super::{Keyword, TokenKind, tokenize};

    #[test]
    fn lexes_case_insensitive_keywords_continuations_and_literals() -> Result<(), Box<dyn std::error::Error>> {
        let code = "FUNCTION Foo(ByVal x As Long) As Double\n  ' comment\n  Rem another comment\n  Foo = &H10 + _\n    3.5 ' inline\n  s = \"a\"\"b\" & #2026-12-18#\nEND FUNCTION\n";
        let toks = tokenize(code)?;
        assert_eq!(toks[0].kind, TokenKind::Kw(Keyword::Function));
        assert_eq!(toks[1].kind, TokenKind::Ident("Foo".into()));
        assert!(toks.iter().any(|t| t.kind == TokenKind::Int(16)));
        assert!(toks.iter().any(|t| t.kind == TokenKind::Float(3.5)));
        assert!(toks.iter().any(|t| t.kind == TokenKind::Str("a\"b".into())));
        assert!(toks.iter().any(|t| matches!(t.kind, TokenKind::Date(_))));
        Ok(())
    }
}
