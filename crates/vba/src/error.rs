//! Error types for MS-OVBA extraction and VBA execution.

use thiserror::Error;

/// Errors produced when reading an OVBA container, parsing VBA code, or executing it.
#[derive(Clone, Debug, PartialEq, Eq, Error)]
pub enum VbaError {
    #[error("invalid OVBA container: {0}")]
    InvalidOvba(String),
    #[error("MS-OVBA decompression error: {0}")]
    Decompress(String),
    #[error("VBA lex error at {line}:{col}: {message}")]
    Lex { line: usize, col: usize, message: String },
    #[error("VBA parse error at {line}:{col}: {message}")]
    Parse { line: usize, col: usize, message: String },
    #[error("VBA runtime error {number}: {message}")]
    Runtime { number: u32, message: String },
    #[error("VBA execution exceeded instruction budget ({0} instructions)")]
    BudgetExceeded(u64),
    #[error("VBA call stack exceeded depth limit ({0})")]
    CallDepthExceeded(usize),
    #[error("unsupported host operation: {0}")]
    HostUnsupported(String),
    #[error("VBA procedure `{0}` not found")]
    ProcNotFound(String),
    #[error("VBA security policy blocked operation: {0}")]
    SecurityBlocked(String),
}

impl VbaError {
    /// Standard VBA runtime error number (`Err.Number`), if applicable.
    pub fn err_number(&self) -> u32 {
        match self {
            VbaError::Runtime { number, .. } => *number,
            VbaError::BudgetExceeded(_) => 57,
            VbaError::CallDepthExceeded(_) => 28,
            VbaError::HostUnsupported(_) => 438,
            VbaError::ProcNotFound(_) => 35,
            VbaError::SecurityBlocked(_) => 70,
            VbaError::InvalidOvba(_) | VbaError::Decompress(_) => 5,
            VbaError::Lex { .. } | VbaError::Parse { .. } => 1004,
        }
    }
}
