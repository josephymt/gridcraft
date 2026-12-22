//! Stateful Excel Object Model [`VbaHost`] implementation backed by [`Workbook`].
//!
//! Bridges `gridcraft-vba`'s decoupled [`VbaHost`] trait to `Workbook` mutations, lazy/batched
//! formula recalculation, `MsgBox` capture, and `InputBox` input queues while keeping `crates/vba`
//! completely independent of `crates/engine`.

use std::collections::VecDeque;
use std::sync::Arc;

use gridcraft_calc::Calc;
use gridcraft_core::{CellRef, RangeRef};
use gridcraft_model::{CalcMode, Sheet, Visibility, Workbook};
use gridcraft_vba::{ObjectHandle, Variant, VbaArray, VbaError, VbaHost};
use serde::Serialize;

mod r1c1;
mod range;
mod range_ops;
mod worksheet_fn;

pub use range::{cell_value_to_variant, color_to_vba_rgb, variant_to_cell_value, vba_rgb_to_color};

/// Maximum number of `Debug.Print` lines captured per VBA execution.
const MAX_DEBUG_OUTPUT_LINES: usize = 10_000;

/// Excel `XlCalculation.xlCalculationAutomatic`.
pub const XL_CALCULATION_AUTOMATIC: i64 = -4105;
/// Excel `XlCalculation.xlCalculationManual`.
pub const XL_CALCULATION_MANUAL: i64 = -4135;
/// Excel `XlCalculation.xlCalculationSemiautomatic`.
pub const XL_CALCULATION_SEMIAUTOMATIC: i64 = -4104;
/// Excel `XlDirection.xlDown`.
pub const XL_DOWN: i64 = -4121;
/// Excel `XlDirection.xlUp`.
pub const XL_UP: i64 = -4162;
/// Excel `XlDirection.xlToLeft`.
pub const XL_TO_LEFT: i64 = -4159;
/// Excel `XlDirection.xlToRight`.
pub const XL_TO_RIGHT: i64 = -4161;
/// Excel `xlNone` (color index / pattern clear).
pub const XL_NONE: i64 = -4142;
/// Excel `XlSortOrder.xlAscending`.
pub const XL_ASCENDING: i64 = 1;
/// Excel `XlSortOrder.xlDescending`.
pub const XL_DESCENDING: i64 = 2;
/// Excel `XlYesNoGuess.xlGuess`.
pub const XL_GUESS: i64 = 0;
/// Excel `XlYesNoGuess.xlYes`.
pub const XL_YES: i64 = 1;
/// Excel `XlYesNoGuess.xlNo`.
pub const XL_NO: i64 = 2;
/// VBA `vbOK` button return value.
pub const VB_OK: i64 = 1;

/// Captured `MsgBox` invocation recorded during VBA execution.
#[derive(Clone, Debug, PartialEq, Eq, Serialize)]
pub struct VbaMessage {
    pub prompt: String,
    pub title: String,
    pub buttons: i64,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum HostObj {
    Application,
    WorksheetFunction,
    Workbooks,
    Workbook,
    Worksheets,
    Worksheet(u64),
    Range { sheet_uid: u64, range: RangeRef },
    RangeRows { sheet_uid: u64, range: RangeRef },
    RangeCols { sheet_uid: u64, range: RangeRef },
    Interior { sheet_uid: u64, range: RangeRef },
    Font { sheet_uid: u64, range: RangeRef },
}

fn runtime_err(number: u32, message: impl Into<String>) -> VbaError {
    VbaError::Runtime { number, message: message.into() }
}

/// Engine-side host adapter executing VBA macros against a mutable [`Workbook`] snapshot.
///
/// Designed to run inside an engine `edit()` COW transaction so unhandled VBA runtime errors roll
/// back atomically without mutating the active document.
pub struct EngineVbaHost<'w> {
    wb: &'w mut Workbook,
    workbook_name: String,
    active_sheet: usize,
    active_cell: CellRef,
    selection_range: RangeRef,
    screen_updating: bool,
    enable_events: bool,
    cut_copy_mode: bool,
    display_alerts: bool,
    status_bar: Variant,
    messages: Vec<VbaMessage>,
    debug_output: Vec<String>,
    input_queue: VecDeque<String>,
    input_prompts: Vec<String>,
    pending_recalc_cells: Vec<(usize, CellRef)>,
    dirty_cells: Vec<(usize, CellRef)>,
    structural: bool,
    had_structural: bool,
    needs_recalc: bool,
    needs_commit_full_recalc: bool,
    calc: Option<Calc>,
    objects: Vec<HostObj>,
}

impl<'w> EngineVbaHost<'w> {
    /// Creates a new host over `wb` with default workbook name and active sheet/selection.
    pub fn new(wb: &'w mut Workbook) -> Self {
        let active_sheet = wb.active_sheet();
        let active_cell = wb.active().map(|s| s.view_active).unwrap_or_default();
        Self::with_context(wb, "Workbook1".to_string(), active_sheet, active_cell, RangeRef::cell(active_cell), true)
    }

    /// Creates a new host bound to an engine document's title, selection, and `EnableEvents` state.
    pub fn with_context(
        wb: &'w mut Workbook,
        workbook_name: String,
        active_sheet: usize,
        active_cell: CellRef,
        selection_range: RangeRef,
        enable_events: bool,
    ) -> Self {
        let clamped_sheet = active_sheet.min(wb.sheets.len().saturating_sub(1));
        Self {
            wb,
            workbook_name,
            active_sheet: clamped_sheet,
            active_cell,
            selection_range,
            screen_updating: true,
            enable_events,
            cut_copy_mode: false,
            display_alerts: true,
            status_bar: Variant::Bool(false),
            messages: Vec::new(),
            debug_output: Vec::new(),
            input_queue: VecDeque::new(),
            input_prompts: Vec::new(),
            pending_recalc_cells: Vec::new(),
            dirty_cells: Vec::new(),
            structural: false,
            had_structural: false,
            needs_recalc: false,
            needs_commit_full_recalc: false,
            calc: None,
            objects: Vec::new(),
        }
    }

    /// Preloads queued `InputBox` responses consumed in FIFO order.
    pub fn with_inputs(mut self, inputs: impl IntoIterator<Item = String>) -> Self {
        self.input_queue.extend(inputs);
        self
    }

    pub fn active_sheet_index(&self) -> usize {
        self.active_sheet
    }

    pub fn active_cell(&self) -> CellRef {
        self.active_cell
    }

    pub fn selection_range(&self) -> RangeRef {
        self.selection_range
    }

    pub fn screen_updating(&self) -> bool {
        self.screen_updating
    }

    pub fn enable_events(&self) -> bool {
        self.enable_events
    }

    pub fn cut_copy_mode(&self) -> bool {
        self.cut_copy_mode
    }

    pub fn display_alerts(&self) -> bool {
        self.display_alerts
    }

    pub fn status_bar(&self) -> &Variant {
        &self.status_bar
    }

    pub fn messages(&self) -> &[VbaMessage] {
        &self.messages
    }

    pub fn take_messages(&mut self) -> Vec<VbaMessage> {
        std::mem::take(&mut self.messages)
    }

    pub fn debug_output(&self) -> &[String] {
        &self.debug_output
    }

    pub fn take_debug_output(&mut self) -> Vec<String> {
        std::mem::take(&mut self.debug_output)
    }

    pub fn input_prompts(&self) -> &[String] {
        &self.input_prompts
    }

    pub fn take_input_prompts(&mut self) -> Vec<String> {
        std::mem::take(&mut self.input_prompts)
    }

    pub fn dirty_cells(&self) -> &[(usize, CellRef)] {
        &self.dirty_cells
    }

    pub fn take_dirty_cells(&mut self) -> Vec<(usize, CellRef)> {
        std::mem::take(&mut self.dirty_cells)
    }

    pub fn had_structural(&self) -> bool {
        self.had_structural
    }

    pub fn needs_recalc(&self) -> bool {
        self.needs_recalc
    }

    pub fn needs_commit_full_recalc(&self) -> bool {
        self.needs_commit_full_recalc
    }

    /// Allocates a [`Range`] handle for `range` on `sheet_idx` (used for `Worksheet_Change(Target)`).
    pub fn range_handle(&mut self, sheet_idx: usize, range: RangeRef) -> Result<ObjectHandle, VbaError> {
        let sheet_uid = self.sheet_uid_at(sheet_idx)?;
        Ok(self.push_obj(HostObj::Range { sheet_uid, range }))
    }

    /// Triggers formula recalculation immediately (used by `Application.Calculate` and automatic reads).
    pub fn recalculate_now(&mut self) {
        let calc = self.calc.get_or_insert_with(|| {
            let mut c = Calc::new();
            c.rebuild(self.wb);
            c
        });
        if self.structural || self.wb.calc.mode == CalcMode::Manual || self.pending_recalc_cells.is_empty() {
            calc.recalc_all(self.wb);
            self.structural = false;
            self.pending_recalc_cells.clear();
        } else {
            let batch = std::mem::take(&mut self.pending_recalc_cells);
            calc.cells_changed(self.wb, &batch);
        }
        self.needs_recalc = false;
    }

    pub(crate) fn push_obj(&mut self, obj: HostObj) -> ObjectHandle {
        self.objects.push(obj);
        ObjectHandle(self.objects.len() as u64)
    }

    pub(crate) fn get_obj(&self, handle: ObjectHandle) -> Option<&HostObj> {
        usize::try_from(handle.0).ok().and_then(|i| i.checked_sub(1)).and_then(|i| self.objects.get(i))
    }

    pub(crate) fn sheet_uid_at(&self, si: usize) -> Result<u64, VbaError> {
        self.wb.sheet(si).map(|s| s.uid.get()).ok_or_else(|| runtime_err(9, "worksheet not found"))
    }

    pub(crate) fn sheet_index_for_uid(&self, uid: u64) -> Result<usize, VbaError> {
        self.wb.sheets.iter().position(|s| s.uid.get() == uid).ok_or_else(|| runtime_err(9, "worksheet no longer exists"))
    }

    pub(crate) fn resolve_sheet_uid(&self, parent: Option<ObjectHandle>) -> Result<u64, VbaError> {
        match parent.and_then(|h| self.get_obj(h)) {
            Some(
                HostObj::Worksheet(uid)
                | HostObj::Range { sheet_uid: uid, .. }
                | HostObj::RangeRows { sheet_uid: uid, .. }
                | HostObj::RangeCols { sheet_uid: uid, .. }
                | HostObj::Interior { sheet_uid: uid, .. }
                | HostObj::Font { sheet_uid: uid, .. },
            ) => Ok(*uid),
            _ => self.sheet_uid_at(self.active_sheet),
        }
    }

    pub(crate) fn mark_dirty(&mut self, si: usize, c: CellRef) {
        self.pending_recalc_cells.push((si, c));
        self.dirty_cells.push((si, c));
        self.needs_recalc = true;
    }

    pub(crate) fn maybe_recalc_before_read(&mut self, si: usize, range: RangeRef) {
        if !self.needs_recalc || self.wb.calc.mode == CalcMode::Manual {
            return;
        }
        let has_formula = self.wb.sheet(si).is_some_and(|sh| {
            if !sh.spill_ranges.is_empty() {
                return true;
            }
            if range.is_single() {
                sh.cell(range.start).is_some_and(|c| c.formula.is_some()) || sh.spill.contains_key(&range.start)
            } else {
                sh.used_range()
                    .and_then(|u| range.intersection(&u))
                    .is_some_and(|r| sh.cells.iter_range(r).any(|(_, c)| c.formula.is_some()))
            }
        });
        if has_formula {
            self.recalculate_now();
        }
    }

    fn get_application_prop(&mut self, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
        match member {
            "calculation" => Ok(Variant::Int(calc_mode_to_xl(self.wb.calc.mode))),
            "screenupdating" => Ok(Variant::Bool(self.screen_updating)),
            "enableevents" => Ok(Variant::Bool(self.enable_events)),
            "cutcopymode" => Ok(Variant::Bool(self.cut_copy_mode)),
            "displayalerts" => Ok(Variant::Bool(self.display_alerts)),
            "statusbar" => Ok(self.status_bar.clone()),
            "worksheetfunction" => Ok(Variant::Object(self.push_obj(HostObj::WorksheetFunction))),
            "activeworkbook" | "thisworkbook" => Ok(Variant::Object(self.active_workbook()?)),
            "activesheet" => Ok(Variant::Object(self.active_sheet()?)),
            "activecell" => {
                let uid = self.sheet_uid_at(self.active_sheet)?;
                Ok(Variant::Object(self.push_obj(HostObj::Range { sheet_uid: uid, range: RangeRef::cell(self.active_cell) })))
            }
            "selection" => {
                let uid = self.sheet_uid_at(self.active_sheet)?;
                Ok(Variant::Object(self.push_obj(HostObj::Range { sheet_uid: uid, range: self.selection_range })))
            }
            "workbooks" => {
                if let Some(key) = args.first() {
                    Ok(Variant::Object(self.workbook(key)?))
                } else {
                    Ok(Variant::Object(self.push_obj(HostObj::Workbooks)))
                }
            }
            "worksheets" | "sheets" => {
                if let Some(key) = args.first() {
                    Ok(Variant::Object(self.worksheet(None, key)?))
                } else {
                    Ok(Variant::Object(self.push_obj(HostObj::Worksheets)))
                }
            }
            "range" if !args.is_empty() && args.len() <= 2 => Ok(Variant::Object(self.resolve_range(None, &args[0], args.get(1))?)),
            "cells" => Ok(Variant::Object(self.resolve_cells(None, args.first(), args.get(1))?)),
            "name" => Ok(Variant::String("GridCraft".into())),
            _ => Err(VbaError::HostUnsupported(format!("Application.{member} not supported"))),
        }
    }

    fn set_application_prop(&mut self, member: &str, args: &[Variant], value: Variant) -> Result<(), VbaError> {
        match member {
            "calculation" => {
                let code = value.to_i64()?;
                let next = xl_to_calc_mode(code)?;
                let prev = self.wb.calc.mode;
                self.wb.calc.mode = next;
                if next != CalcMode::Manual && prev == CalcMode::Manual {
                    self.needs_commit_full_recalc = true;
                    if self.needs_recalc {
                        self.recalculate_now();
                    }
                }
                Ok(())
            }
            "screenupdating" => {
                self.screen_updating = value.to_bool()?;
                Ok(())
            }
            "enableevents" => {
                self.enable_events = value.to_bool()?;
                Ok(())
            }
            "cutcopymode" => {
                self.cut_copy_mode = value.to_bool()?;
                Ok(())
            }
            "displayalerts" => {
                self.display_alerts = value.to_bool()?;
                Ok(())
            }
            "statusbar" => {
                if matches!(value, Variant::Bool(false) | Variant::Empty) {
                    self.status_bar = Variant::Bool(false);
                } else {
                    self.status_bar = Variant::String(value.to_vba_string()?);
                }
                Ok(())
            }
            "range" => {
                let first = args.first().ok_or_else(|| runtime_err(450, "Range requires an address"))?;
                let sub = self.resolve_range(None, first, args.get(1))?;
                self.set_handle_value(sub, value)
            }
            "cells" => {
                let sub = self.resolve_cells(None, args.first(), args.get(1))?;
                self.set_handle_value(sub, value)
            }
            _ => Err(VbaError::HostUnsupported(format!("Application.{member} assignment not supported"))),
        }
    }

    fn call_application_method(&mut self, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
        match member {
            "calculate" => {
                self.recalculate_now();
                Ok(Variant::Empty)
            }
            "inputbox" => {
                let prompt = args.first().map(Variant::to_vba_string).transpose()?.unwrap_or_default();
                let title = args.get(1).map(Variant::to_vba_string).transpose()?;
                let default = args.get(2).map(Variant::to_vba_string).transpose()?;
                Ok(Variant::String(self.input_box(&prompt, title.as_deref(), default.as_deref())?))
            }
            _ => Err(VbaError::HostUnsupported(format!("Application.{member} method not supported"))),
        }
    }

    fn get_workbooks_prop(&mut self, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
        match member {
            "count" => Ok(Variant::Int(1)),
            "item" => {
                let key = args.first().ok_or_else(|| runtime_err(450, "Workbooks.Item requires a key"))?;
                Ok(Variant::Object(self.workbook(key)?))
            }
            "value" if args.is_empty() => {
                let wb = self.push_obj(HostObj::Workbook);
                Ok(Variant::Array(VbaArray::new_1d(1, vec![Variant::Object(wb)])?))
            }
            _ => Err(VbaError::HostUnsupported(format!("Workbooks.{member} not supported"))),
        }
    }

    fn get_workbook_prop(&mut self, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
        match member {
            "name" => Ok(Variant::String(self.workbook_name.clone())),
            "activesheet" => Ok(Variant::Object(self.active_sheet()?)),
            "worksheets" | "sheets" => {
                if let Some(key) = args.first() {
                    Ok(Variant::Object(self.worksheet(None, key)?))
                } else {
                    Ok(Variant::Object(self.push_obj(HostObj::Worksheets)))
                }
            }
            _ => Err(VbaError::HostUnsupported(format!("Workbook.{member} not supported"))),
        }
    }

    fn get_worksheets_prop(&mut self, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
        match member {
            "count" => Ok(Variant::Int(self.wb.sheets.len() as i64)),
            "item" => {
                let key = args.first().ok_or_else(|| runtime_err(450, "Worksheets.Item requires a key"))?;
                Ok(Variant::Object(self.worksheet(None, key)?))
            }
            "value" if args.is_empty() => {
                let uids: Vec<u64> = self.wb.sheets.iter().map(|s| s.uid.get()).collect();
                let items: Vec<Variant> = uids.into_iter().map(|uid| Variant::Object(self.push_obj(HostObj::Worksheet(uid)))).collect();
                Ok(Variant::Array(VbaArray::new_1d(1, items)?))
            }
            _ => Err(VbaError::HostUnsupported(format!("Worksheets.{member} not supported"))),
        }
    }

    fn call_worksheets_method(&mut self, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
        if member != "add" {
            return Err(VbaError::HostUnsupported(format!("Worksheets.{member} method not supported")));
        }
        if self.wb.protected_structure {
            return Err(runtime_err(1004, "workbook structure is protected"));
        }
        let insert_at = self.resolve_add_sheet_position(args)?;
        let name = self.wb.next_sheet_name();
        let sheet = Sheet::new(name);
        let uid = sheet.uid.get();
        self.wb.sheets.insert(insert_at, Arc::new(sheet));
        for n in self.wb.names_mut().iter_mut() {
            if let Some(sc) = n.scope.as_mut()
                && *sc >= insert_at
            {
                *sc += 1;
            }
        }
        self.active_sheet = insert_at;
        self.wb.set_active_sheet(insert_at);
        self.structural = true;
        self.had_structural = true;
        self.needs_recalc = true;
        Ok(Variant::Object(self.push_obj(HostObj::Worksheet(uid))))
    }

    fn resolve_add_sheet_position(&self, args: &[Variant]) -> Result<usize, VbaError> {
        if let Some(Variant::Object(h)) = args.first()
            && *h != ObjectHandle::NOTHING
            && let Some(HostObj::Worksheet(uid)) = self.get_obj(*h)
        {
            return self.sheet_index_for_uid(*uid);
        }
        if let Some(Variant::Object(h)) = args.get(1)
            && *h != ObjectHandle::NOTHING
            && let Some(HostObj::Worksheet(uid)) = self.get_obj(*h)
        {
            return Ok((self.sheet_index_for_uid(*uid)? + 1).min(self.wb.sheets.len()));
        }
        Ok(self.wb.sheets.len())
    }

    fn get_worksheet_prop(&mut self, handle: ObjectHandle, sheet_uid: u64, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
        let si = self.sheet_index_for_uid(sheet_uid)?;
        match member {
            "name" => {
                let name = self.wb.sheet(si).map(|s| s.name.clone()).unwrap_or_default();
                Ok(Variant::String(name))
            }
            "index" => Ok(Variant::Int((si + 1) as i64)),
            "usedrange" => {
                let used = self.wb.sheet(si).and_then(Sheet::used_range).unwrap_or_else(|| RangeRef::cell(CellRef::new(0, 0)));
                Ok(Variant::Object(self.push_obj(HostObj::Range { sheet_uid, range: used })))
            }
            "range" if !args.is_empty() && args.len() <= 2 => Ok(Variant::Object(self.resolve_range(Some(handle), &args[0], args.get(1))?)),
            "cells" => Ok(Variant::Object(self.resolve_cells(Some(handle), args.first(), args.get(1))?)),
            "rows" => {
                if let Some(arg) = args.first() {
                    let r = range::parse_sheet_rows_arg(arg)?;
                    Ok(Variant::Object(self.push_obj(HostObj::Range { sheet_uid, range: r })))
                } else {
                    Ok(Variant::Object(self.push_obj(HostObj::RangeRows { sheet_uid, range: RangeRef::all() })))
                }
            }
            "columns" => {
                if let Some(arg) = args.first() {
                    let r = range::parse_sheet_cols_arg(arg)?;
                    Ok(Variant::Object(self.push_obj(HostObj::Range { sheet_uid, range: r })))
                } else {
                    Ok(Variant::Object(self.push_obj(HostObj::RangeCols { sheet_uid, range: RangeRef::all() })))
                }
            }
            "parent" => Ok(Variant::Object(self.active_workbook()?)),
            _ => Err(VbaError::HostUnsupported(format!("Worksheet.{member} not supported"))),
        }
    }

    fn set_worksheet_prop(
        &mut self,
        handle: ObjectHandle,
        sheet_uid: u64,
        member: &str,
        args: &[Variant],
        value: Variant,
    ) -> Result<(), VbaError> {
        let si = self.sheet_index_for_uid(sheet_uid)?;
        match member {
            "name" => {
                if self.wb.protected_structure {
                    return Err(runtime_err(1004, "workbook structure is protected"));
                }
                let new_name = value.to_vba_string()?.trim().to_string();
                self.wb.check_sheet_name(&new_name, Some(si)).map_err(|msg| runtime_err(1004, msg))?;
                let old_name = self.wb.sheet(si).map(|s| s.name.clone()).unwrap_or_default();
                if let Some(sh) = self.wb.sheet_mut(si) {
                    sh.name = new_name.clone();
                }
                self.wb.rewrite_references(&|_, e| gridcraft_formula::adjust::rename_sheet(e, &old_name, &new_name));
                self.structural = true;
                self.had_structural = true;
                self.needs_recalc = true;
                Ok(())
            }
            "range" => {
                let first = args.first().ok_or_else(|| runtime_err(450, "Range requires an address"))?;
                let sub = self.resolve_range(Some(handle), first, args.get(1))?;
                self.set_handle_value(sub, value)
            }
            "cells" => {
                let sub = self.resolve_cells(Some(handle), args.first(), args.get(1))?;
                self.set_handle_value(sub, value)
            }
            "rows" | "columns" => {
                let Variant::Object(sub) = self.get_worksheet_prop(handle, sheet_uid, member, args)? else {
                    return Err(runtime_err(424, "expected Range object"));
                };
                self.set_handle_value(sub, value)
            }
            _ => Err(VbaError::HostUnsupported(format!("Worksheet.{member} assignment not supported"))),
        }
    }

    fn call_worksheet_method(&mut self, sheet_uid: u64, member: &str) -> Result<Variant, VbaError> {
        let si = self.sheet_index_for_uid(sheet_uid)?;
        match member {
            "activate" | "select" => {
                self.active_sheet = si;
                self.wb.set_active_sheet(si);
                Ok(Variant::Empty)
            }
            "calculate" => {
                self.recalculate_now();
                Ok(Variant::Empty)
            }
            "delete" => {
                self.delete_worksheet(si)?;
                Ok(Variant::Bool(true))
            }
            _ => Err(VbaError::HostUnsupported(format!("Worksheet.{member} method not supported"))),
        }
    }

    fn delete_worksheet(&mut self, si: usize) -> Result<(), VbaError> {
        if self.wb.protected_structure {
            return Err(runtime_err(1004, "workbook structure is protected"));
        }
        let target_visible = self.wb.sheet(si).is_some_and(|s| s.visibility == Visibility::Visible);
        let visible_count = self.wb.sheets.iter().filter(|s| s.visibility == Visibility::Visible).count();
        if self.wb.sheets.len() <= 1 || (target_visible && visible_count <= 1) {
            return Err(runtime_err(1004, "A workbook must contain at least one visible worksheet."));
        }
        let name = self.wb.sheet(si).map(|s| s.name.clone()).unwrap_or_default();
        let order: Vec<String> = self.wb.sheets.iter().map(|s| s.name.clone()).collect();
        self.wb.sheets.remove(si);
        self.wb.names_mut().retain(|n| n.scope != Some(si));
        self.wb.rewrite_references(&|_, e| gridcraft_formula::adjust::delete_sheet(e, &name, &order));
        for n in self.wb.names_mut().iter_mut() {
            if let Some(sc) = n.scope.as_mut()
                && *sc > si
            {
                *sc -= 1;
            }
        }
        if self.active_sheet >= self.wb.sheets.len() || self.active_sheet > si {
            self.active_sheet = self.active_sheet.saturating_sub(1).min(self.wb.sheets.len().saturating_sub(1));
        }
        self.wb.set_active_sheet(self.active_sheet);
        self.structural = true;
        self.had_structural = true;
        self.needs_recalc = true;
        self.needs_commit_full_recalc = true;
        Ok(())
    }
}

fn calc_mode_to_xl(mode: CalcMode) -> i64 {
    match mode {
        CalcMode::Automatic => XL_CALCULATION_AUTOMATIC,
        CalcMode::Manual => XL_CALCULATION_MANUAL,
        CalcMode::AutomaticExceptTables => XL_CALCULATION_SEMIAUTOMATIC,
    }
}

fn xl_to_calc_mode(code: i64) -> Result<CalcMode, VbaError> {
    match code {
        XL_CALCULATION_AUTOMATIC => Ok(CalcMode::Automatic),
        XL_CALCULATION_MANUAL => Ok(CalcMode::Manual),
        XL_CALCULATION_SEMIAUTOMATIC => Ok(CalcMode::AutomaticExceptTables),
        _ => Err(runtime_err(1004, format!("invalid Application.Calculation mode {code}"))),
    }
}

impl VbaHost for EngineVbaHost<'_> {
    fn application(&mut self) -> Result<ObjectHandle, VbaError> {
        Ok(self.push_obj(HostObj::Application))
    }

    fn active_workbook(&mut self) -> Result<ObjectHandle, VbaError> {
        Ok(self.push_obj(HostObj::Workbook))
    }

    fn active_sheet(&mut self) -> Result<ObjectHandle, VbaError> {
        let uid = self.sheet_uid_at(self.active_sheet)?;
        Ok(self.push_obj(HostObj::Worksheet(uid)))
    }

    fn workbook(&mut self, key: &Variant) -> Result<ObjectHandle, VbaError> {
        match key {
            Variant::Int(_) | Variant::Double(_) => {
                if key.to_i64()? == 1 {
                    Ok(self.push_obj(HostObj::Workbook))
                } else {
                    Err(runtime_err(9, "workbook index out of range"))
                }
            }
            _ => {
                let name = key.to_vba_string()?;
                let stem = self.workbook_name.rsplit_once('.').map_or(self.workbook_name.as_str(), |(s, _)| s);
                if name.eq_ignore_ascii_case(&self.workbook_name) || name.eq_ignore_ascii_case(stem) {
                    Ok(self.push_obj(HostObj::Workbook))
                } else {
                    Err(runtime_err(9, format!("workbook `{name}` not found")))
                }
            }
        }
    }

    fn worksheet(&mut self, _workbook: Option<ObjectHandle>, key: &Variant) -> Result<ObjectHandle, VbaError> {
        let si = match key {
            Variant::Int(_) | Variant::Double(_) => {
                let idx = usize::try_from(key.to_i64()?).ok().and_then(|n| n.checked_sub(1));
                idx.filter(|&i| i < self.wb.sheets.len())
            }
            _ => {
                let name = key.to_vba_string()?;
                self.wb.sheet_index(&name)
            }
        }
        .ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        let uid = self.sheet_uid_at(si)?;
        Ok(self.push_obj(HostObj::Worksheet(uid)))
    }

    fn range(&mut self, sheet: Option<ObjectHandle>, arg1: &Variant, arg2: Option<&Variant>) -> Result<ObjectHandle, VbaError> {
        self.resolve_range(sheet, arg1, arg2)
    }

    fn cells(&mut self, sheet: Option<ObjectHandle>, row: Option<&Variant>, col: Option<&Variant>) -> Result<ObjectHandle, VbaError> {
        self.resolve_cells(sheet, row, col)
    }

    fn get_property(&mut self, object: ObjectHandle, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
        let Some(&obj) = self.get_obj(object) else {
            return Err(runtime_err(424, "invalid host object"));
        };
        let lower = member.to_ascii_lowercase();
        match obj {
            HostObj::Application => self.get_application_prop(&lower, args),
            HostObj::WorksheetFunction => Err(VbaError::HostUnsupported(format!("WorksheetFunction.{member} is a method"))),
            HostObj::Workbooks => self.get_workbooks_prop(&lower, args),
            HostObj::Workbook => self.get_workbook_prop(&lower, args),
            HostObj::Worksheets => self.get_worksheets_prop(&lower, args),
            HostObj::Worksheet(uid) => self.get_worksheet_prop(object, uid, &lower, args),
            HostObj::Range { sheet_uid, range } => self.get_range_prop(sheet_uid, range, &lower, args),
            HostObj::RangeRows { sheet_uid, range } => self.get_range_rows_prop(sheet_uid, range, &lower, args),
            HostObj::RangeCols { sheet_uid, range } => self.get_range_cols_prop(sheet_uid, range, &lower, args),
            HostObj::Interior { sheet_uid, range } => self.get_interior_prop(sheet_uid, range, &lower),
            HostObj::Font { sheet_uid, range } => self.get_font_prop(sheet_uid, range, &lower),
        }
    }

    fn set_property(&mut self, object: ObjectHandle, member: &str, args: &[Variant], value: Variant) -> Result<(), VbaError> {
        let Some(&obj) = self.get_obj(object) else {
            return Err(runtime_err(424, "invalid host object"));
        };
        let lower = member.to_ascii_lowercase();
        match obj {
            HostObj::Application => self.set_application_prop(&lower, args, value),
            HostObj::Worksheet(uid) => self.set_worksheet_prop(object, uid, &lower, args, value),
            HostObj::Range { sheet_uid, range } => self.set_range_prop(object, sheet_uid, range, &lower, args, value),
            HostObj::RangeRows { sheet_uid, range } | HostObj::RangeCols { sheet_uid, range } => {
                if lower == "item" {
                    let Variant::Object(sub) = self.get_property(object, "item", args)? else {
                        return Err(runtime_err(424, "expected Range object"));
                    };
                    self.set_handle_value(sub, value)
                } else {
                    self.set_range_prop(object, sheet_uid, range, &lower, args, value)
                }
            }
            HostObj::Interior { sheet_uid, range } => self.set_interior_prop(sheet_uid, range, &lower, value),
            HostObj::Font { sheet_uid, range } => self.set_font_prop(sheet_uid, range, &lower, value),
            HostObj::WorksheetFunction | HostObj::Workbooks | HostObj::Workbook | HostObj::Worksheets => {
                Err(VbaError::HostUnsupported(format!("property assignment `{member}` not supported")))
            }
        }
    }

    fn call_method(&mut self, object: ObjectHandle, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
        let Some(&obj) = self.get_obj(object) else {
            return Err(runtime_err(424, "invalid host object"));
        };
        let lower = member.to_ascii_lowercase();
        match obj {
            HostObj::Application => self.call_application_method(&lower, args),
            HostObj::WorksheetFunction => self.call_worksheet_function(&lower, args),
            HostObj::Workbook if lower == "activate" => Ok(Variant::Empty),
            HostObj::Worksheets => self.call_worksheets_method(&lower, args),
            HostObj::Worksheet(uid) => self.call_worksheet_method(uid, &lower),
            HostObj::Range { sheet_uid, range }
            | HostObj::RangeRows { sheet_uid, range }
            | HostObj::RangeCols { sheet_uid, range } => self.call_range_method(sheet_uid, range, &lower, args),
            _ => Err(VbaError::HostUnsupported(format!("method `{member}` not supported"))),
        }
    }

    fn msg_box(&mut self, prompt: &str, buttons: i64, title: Option<&str>) -> Result<i64, VbaError> {
        self.messages.push(VbaMessage { prompt: prompt.to_string(), title: title.unwrap_or_default().to_string(), buttons });
        Ok(VB_OK)
    }

    fn input_box(&mut self, prompt: &str, _title: Option<&str>, default: Option<&str>) -> Result<String, VbaError> {
        self.input_prompts.push(prompt.to_string());
        Ok(self.input_queue.pop_front().unwrap_or_else(|| default.unwrap_or_default().to_string()))
    }

    fn debug_print(&mut self, text: &str) {
        if self.debug_output.len() < MAX_DEBUG_OUTPUT_LINES {
            self.debug_output.push(text.to_string());
        }
    }
}

#[cfg(test)]
mod tests;
