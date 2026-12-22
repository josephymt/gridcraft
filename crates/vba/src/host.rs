//! Decoupled host interface for Excel Object Model interactions (`Application`, `Workbook`,
//! `Worksheet`, `Range`, `Cells`, `MsgBox`, `InputBox`).

use crate::error::VbaError;
use crate::variant::{ObjectHandle, Variant};

/// Host bridge implemented by the spreadsheet engine or calculation context.
/// Keeping this trait in `crates/vba` ensures zero dependency on `engine` or `ui-egui`.
pub trait VbaHost {
    fn application(&mut self) -> Result<ObjectHandle, VbaError> {
        Err(VbaError::HostUnsupported("Application object not available".into()))
    }

    fn active_workbook(&mut self) -> Result<ObjectHandle, VbaError> {
        Err(VbaError::HostUnsupported("ActiveWorkbook not available".into()))
    }

    fn active_sheet(&mut self) -> Result<ObjectHandle, VbaError> {
        Err(VbaError::HostUnsupported("ActiveSheet not available".into()))
    }

    fn workbook(&mut self, _name: &Variant) -> Result<ObjectHandle, VbaError> {
        Err(VbaError::HostUnsupported("Workbooks lookup not available".into()))
    }

    fn worksheet(&mut self, _workbook: Option<ObjectHandle>, _key: &Variant) -> Result<ObjectHandle, VbaError> {
        Err(VbaError::HostUnsupported("Worksheets lookup not available".into()))
    }

    fn range(&mut self, _sheet: Option<ObjectHandle>, _arg1: &Variant, _arg2: Option<&Variant>) -> Result<ObjectHandle, VbaError> {
        Err(VbaError::HostUnsupported("Range lookup not available".into()))
    }

    fn cells(&mut self, _sheet: Option<ObjectHandle>, _row: Option<&Variant>, _col: Option<&Variant>) -> Result<ObjectHandle, VbaError> {
        Err(VbaError::HostUnsupported("Cells lookup not available".into()))
    }

    fn get_property(&mut self, _object: ObjectHandle, member: &str, _args: &[Variant]) -> Result<Variant, VbaError> {
        Err(VbaError::HostUnsupported(format!("property `{member}` not supported on host object")))
    }

    fn set_property(&mut self, _object: ObjectHandle, member: &str, _args: &[Variant], _value: Variant) -> Result<(), VbaError> {
        Err(VbaError::HostUnsupported(format!("property assignment `{member}` not supported on host object")))
    }

    fn call_method(&mut self, _object: ObjectHandle, member: &str, _args: &[Variant]) -> Result<Variant, VbaError> {
        Err(VbaError::HostUnsupported(format!("method `{member}` not supported on host object")))
    }

    fn msg_box(&mut self, _prompt: &str, _buttons: i64, _title: Option<&str>) -> Result<i64, VbaError> {
        Ok(1)
    }

    fn input_box(&mut self, _prompt: &str, _title: Option<&str>, default: Option<&str>) -> Result<String, VbaError> {
        Ok(default.unwrap_or_default().to_string())
    }

    /// Receives output from VBA `Debug.Print` statements.
    fn debug_print(&mut self, _text: &str) {}
}

/// Default no-op host used when running standalone VBA scripts or UDF tests without a UI/engine.
#[derive(Clone, Copy, Debug, Default)]
pub struct NoOpHost;

impl VbaHost for NoOpHost {}
