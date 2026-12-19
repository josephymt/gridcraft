//! Pure-Rust Microsoft Excel VBA (`xl/vbaProject.bin` MS-OVBA extraction and VBA interpreter).
#![deny(clippy::unwrap_used, clippy::expect_used, clippy::panic, clippy::unimplemented, clippy::todo, clippy::unreachable)]
#![forbid(unsafe_code)]

pub mod ast;
pub mod error;
pub mod host;
pub mod lexer;
pub mod objects;
pub mod ovba;
pub mod parser;
pub mod stdlib;
pub mod userform;
pub mod variant;
pub mod vm;

pub use error::VbaError;
pub use host::{NoOpHost, VbaHost};
pub use ovba::{
    MAX_DECOMPRESSED_BYTES, MacroTrust, ModuleKind, VbaModule, VbaProject, build_ovba_project_bin,
    build_ovba_project_bin_from_modules, compress_ovba, decompress_ovba, extract_ovba_modules,
};
pub use parser::parse_module;
pub use userform::{UserFormControl, UserFormControlKind, UserFormSpec, parse_userform_spec};
pub use variant::{CmpOp, ObjectHandle, Variant, VbaArray};
pub use vm::{SubInfo, UdfInfo, VbaPolicy, VbaProgram, Vm, VmConfig, eval_udf, run_source_function};
