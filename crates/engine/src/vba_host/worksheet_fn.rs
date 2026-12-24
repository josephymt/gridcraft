//! `Application.WorksheetFunction` dispatch backed by GridCraft's formula evaluation engine.

use std::sync::Arc;

use gridcraft_core::{CellError, RangeRef, Value};
use gridcraft_formula::{Anchor, Expr, RefKind, Reference, SheetSel};
use gridcraft_vba::{ObjectHandle, Variant, VbaArray, VbaError};

use super::range::{MAX_VBA_RANGE_CELLS, cell_value_to_variant, error_from_code};
use super::{EngineVbaHost, HostObj};

fn runtime_err(number: u32, message: impl Into<String>) -> VbaError {
    VbaError::Runtime { number, message: message.into() }
}

impl EngineVbaHost<'_> {
    /// Invokes a worksheet function via `Application.WorksheetFunction.<Name>(...)`.
    ///
    /// Recalculates referenced sheet ranges first if needed, evaluates the call through
    /// `gridcraft_calc::evaluate_expr` (covering both `gridcraft_functions` and special forms such
    /// as `INDEX`, `IFERROR`, `XLOOKUP`, `SUMIF`), and raises VBA runtime error 1004 on any
    /// spreadsheet error result just like Excel.
    pub(super) fn call_worksheet_function(&mut self, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
        let upper = member.to_ascii_uppercase();
        if !gridcraft_calc::is_known_function(&upper) {
            return Err(runtime_err(438, format!("Object doesn't support WorksheetFunction.{member}")));
        }

        self.pre_recalc_worksheet_fn_args(args)?;

        let mut expr_args = Vec::with_capacity(args.len());
        for arg in args {
            expr_args.push(self.variant_to_formula_expr(arg)?);
        }

        let call = Expr::Call(upper, expr_args);
        let value = gridcraft_calc::evaluate_expr(self.wb, self.active_sheet, self.active_cell, &call);
        if let Value::Error(err) = value {
            return Err(runtime_err(1004, format!("Unable to get the {member} property of the WorksheetFunction class ({err})")));
        }
        Ok(cell_value_to_variant(&value))
    }

    fn pre_recalc_worksheet_fn_args(&mut self, args: &[Variant]) -> Result<(), VbaError> {
        let mut ranges: Vec<(usize, RangeRef)> = Vec::new();
        for arg in args {
            if let Variant::Object(handle) = arg
                && *handle != ObjectHandle::NOTHING
                && let Some(obj) = self.get_obj(*handle).copied()
            {
                let target = match obj {
                    HostObj::Range { sheet_uid, range } | HostObj::RangeRows { sheet_uid, range } | HostObj::RangeCols { sheet_uid, range } => {
                        Some((sheet_uid, range))
                    }
                    _ => None,
                };
                if let Some((sheet_uid, range)) = target {
                    let si = self.sheet_index_for_uid(sheet_uid)?;
                    ranges.push((si, range));
                }
            }
        }
        for (si, range) in ranges {
            self.maybe_recalc_before_read(si, range);
        }
        Ok(())
    }

    fn variant_to_formula_expr(&self, v: &Variant) -> Result<Expr, VbaError> {
        match v {
            Variant::Object(handle) if *handle != ObjectHandle::NOTHING => self.object_to_formula_expr(*handle),
            Variant::Object(_) => Err(runtime_err(1004, "WorksheetFunction received Nothing object")),
            Variant::Array(arr) => array_to_formula_expr(arr),
            scalar => Ok(scalar_variant_to_expr(scalar)),
        }
    }

    fn object_to_formula_expr(&self, handle: ObjectHandle) -> Result<Expr, VbaError> {
        let Some(&obj) = self.get_obj(handle) else {
            return Err(runtime_err(424, "invalid host object"));
        };
        let (sheet_uid, range) = match obj {
            HostObj::Range { sheet_uid, range } | HostObj::RangeRows { sheet_uid, range } | HostObj::RangeCols { sheet_uid, range } => {
                (sheet_uid, range)
            }
            _ => return Err(runtime_err(1004, "WorksheetFunction object argument must be a Range")),
        };
        let si = self.sheet_index_for_uid(sheet_uid)?;
        let sheet = if si == self.active_sheet {
            SheetSel::Current
        } else {
            let name = self.wb.sheet(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?.name.clone();
            SheetSel::Named(name)
        };
        let kind = range_to_ref_kind(range);
        Ok(Expr::Ref(Reference { sheet, kind }))
    }
}

fn range_to_ref_kind(range: RangeRef) -> RefKind {
    if range.is_single() {
        RefKind::Cell(abs_anchor(range.start.row, range.start.col))
    } else if range.is_full_rows() && !range.is_full_cols() {
        RefKind::Rows(range.start.row, true, range.end.row, true)
    } else if range.is_full_cols() && !range.is_full_rows() {
        RefKind::Cols(range.start.col, true, range.end.col, true)
    } else {
        RefKind::Range(abs_anchor(range.start.row, range.start.col), abs_anchor(range.end.row, range.end.col))
    }
}

fn abs_anchor(row: u32, col: u32) -> Anchor {
    Anchor { row, col, row_abs: true, col_abs: true }
}

fn scalar_variant_to_expr(v: &Variant) -> Expr {
    match v {
        Variant::Empty | Variant::Null => Expr::Missing,
        Variant::Bool(b) => Expr::Bool(*b),
        Variant::Int(i) => Expr::Number(*i as f64),
        Variant::Double(d) | Variant::Date(d) => {
            if d.is_finite() {
                Expr::Number(*d)
            } else {
                Expr::Error(CellError::Num)
            }
        }
        Variant::String(s) => Expr::Text(Arc::from(s.as_str())),
        Variant::Error(code) => Expr::Error(error_from_code(*code)),
        Variant::Array(_) | Variant::Object(_) => Expr::Error(CellError::Value),
    }
}

fn array_to_formula_expr(arr: &VbaArray) -> Result<Expr, VbaError> {
    if (arr.data.len() as u64) > MAX_VBA_RANGE_CELLS {
        return Err(runtime_err(7, "array too large for WorksheetFunction"));
    }
    match *arr.bounds.as_slice() {
        [(lo, hi)] => {
            let mut row = Vec::with_capacity(arr.data.len());
            for idx in lo..=hi {
                let item = arr.get(&[idx])?;
                row.push(scalar_variant_to_expr(item));
            }
            Ok(Expr::Array(vec![row]))
        }
        [(r_lo, r_hi), (c_lo, c_hi)] => {
            let r_len = (r_hi - r_lo + 1).max(0) as usize;
            let c_len = (c_hi - c_lo + 1).max(0) as usize;
            let mut rows = Vec::with_capacity(r_len);
            for ri in r_lo..=r_hi {
                let mut row = Vec::with_capacity(c_len);
                for ci in c_lo..=c_hi {
                    let item = arr.get(&[ri, ci])?;
                    row.push(scalar_variant_to_expr(item));
                }
                rows.push(row);
            }
            Ok(Expr::Array(rows))
        }
        _ => Err(runtime_err(13, "WorksheetFunction only accepts 1D or 2D arrays")),
    }
}
