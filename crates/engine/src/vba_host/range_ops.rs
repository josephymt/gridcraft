//! Extended `Range` operations: `FormulaR1C1`, `HasFormula`, `RowHeight`, `ColumnWidth`,
//! `Find`, and `Sort`.

use std::cmp::Ordering;
use std::sync::Arc;

use gridcraft_core::{CellRef, RangeRef, Value};
use gridcraft_model::{Cell, Formula, Sheet, StyleId, points_to_chars};
use gridcraft_vba::{ObjectHandle, Variant, VbaArray, VbaError};

use super::r1c1::{cell_formula_r1c1_string, r1c1_to_a1};
use super::range::{MAX_VBA_RANGE_CELLS, cell_value_to_variant};
use super::{EngineVbaHost, HostObj, XL_ASCENDING, XL_DESCENDING, XL_GUESS, XL_NO, XL_YES};

fn runtime_err(number: u32, message: impl Into<String>) -> VbaError {
    VbaError::Runtime { number, message: message.into() }
}

impl EngineVbaHost<'_> {
    /// Reads `Range.FormulaR1C1` as a scalar string (1x1) or 1-based 2D `VbaArray`.
    pub(super) fn read_range_formula_r1c1(&self, sheet_uid: u64, range: RangeRef) -> Result<Variant, VbaError> {
        let si = self.sheet_index_for_uid(sheet_uid)?;
        let sh = self.wb.sheet(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        if range.is_single() {
            return Ok(Variant::String(cell_formula_r1c1_string(sh, range.start)));
        }
        if range.count() > MAX_VBA_RANGE_CELLS {
            return Err(runtime_err(7, "range too large for VBA FormulaR1C1 read"));
        }
        let rows = range.height() as usize;
        let cols = range.width() as usize;
        let mut data = Vec::with_capacity(rows * cols);
        for c in range.iter() {
            data.push(Variant::String(cell_formula_r1c1_string(sh, c)));
        }
        Ok(Variant::Array(VbaArray::with_bounds(vec![(1, rows as i64), (1, cols as i64)], data)?))
    }

    /// Writes `Range.FormulaR1C1` (scalar or 2D array), converting `=...` R1C1 strings relative to
    /// each target cell and coercing non-formula values cleanly.
    pub(super) fn write_range_formula_r1c1(&mut self, sheet_uid: u64, range: RangeRef, value: Variant) -> Result<(), VbaError> {
        let resolved = self.unwrap_object_value(value)?;
        let si = self.sheet_index_for_uid(sheet_uid)?;
        if range.count() > MAX_VBA_RANGE_CELLS {
            return Err(runtime_err(7, "range too large for VBA FormulaR1C1 assignment"));
        }
        if let Variant::Array(arr) = resolved {
            return self.write_formula_r1c1_array(si, range, &arr);
        }
        let text = resolved.to_vba_string()?;
        for c in range.iter() {
            self.write_single_cell_formula_r1c1(si, c, &text)?;
        }
        Ok(())
    }

    fn write_formula_r1c1_array(&mut self, si: usize, range: RangeRef, arr: &VbaArray) -> Result<(), VbaError> {
        let [(r_lo, r_hi), (c_lo, c_hi)] = *arr.bounds.as_slice() else {
            return Err(runtime_err(13, "Range.FormulaR1C1 array must be 2D"));
        };
        for (dr, r) in (range.start.row..=range.end.row).enumerate() {
            for (dc, c) in (range.start.col..=range.end.col).enumerate() {
                let ri = r_lo + dr as i64;
                let ci = c_lo + dc as i64;
                let text = if ri <= r_hi && ci <= c_hi {
                    arr.get(&[ri, ci])?.to_vba_string()?
                } else {
                    String::new()
                };
                self.write_single_cell_formula_r1c1(si, CellRef::new(r, c), &text)?;
            }
        }
        Ok(())
    }

    fn write_single_cell_formula_r1c1(&mut self, si: usize, c: CellRef, text: &str) -> Result<(), VbaError> {
        let date_system = self.wb.date_system;
        let a1_formula = if text.starts_with('=') { Some(r1c1_to_a1(text, c)?) } else { None };
        let sh = self.wb.sheet_mut(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        let style = sh.style_id(c);
        if let Some(a1) = a1_formula {
            let mut cell = Cell::formula(Formula::new(&a1));
            cell.style = style;
            sh.set_cell(c, cell);
        } else if text.is_empty() {
            if style == StyleId::DEFAULT {
                sh.remove_cell(c);
            } else {
                sh.set_cell(c, Cell::styled(Value::Empty, style));
            }
        } else {
            let parsed = gridcraft_core::parse::parse_input(text, date_system);
            sh.set_cell(c, Cell::styled(gridcraft_core::cap_value(parsed.value), style));
        }
        self.mark_dirty(si, c);
        Ok(())
    }

    /// Reads `Range.HasFormula`: `True` if all cells have formulas, `False` if none, `Null` if mixed.
    pub(super) fn read_range_has_formula(&self, sheet_uid: u64, range: RangeRef) -> Result<Variant, VbaError> {
        let si = self.sheet_index_for_uid(sheet_uid)?;
        let sh = self.wb.sheet(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        if range.is_single() {
            let has = sh.cell(range.start).is_some_and(|c| c.formula.is_some());
            return Ok(Variant::Bool(has));
        }
        let Some(used) = sh.used_range().and_then(|u| range.intersection(&u)) else {
            return Ok(Variant::Bool(false));
        };
        let formula_count = sh.cells.iter_range(used).filter(|(_, c)| c.formula.is_some()).count() as u64;
        if formula_count == 0 {
            Ok(Variant::Bool(false))
        } else if formula_count == range.count() {
            Ok(Variant::Bool(true))
        } else {
            Ok(Variant::Null)
        }
    }

    /// Reads `Range.RowHeight` in points (`Null` if rows in the range have differing heights).
    pub(super) fn read_row_height(&self, sheet_uid: u64, range: RangeRef) -> Result<Variant, VbaError> {
        let si = self.sheet_index_for_uid(sheet_uid)?;
        let sh = self.wb.sheet(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        let first_px = sh.row_height(range.start.row);
        if range.height() == 1 {
            return Ok(Variant::Double(f64::from(first_px) * 3.0 / 4.0));
        }
        let mut custom_count: u32 = 0;
        for (&r, _) in sh.rows.range(range.start.row..=range.end.row) {
            custom_count += 1;
            if (sh.row_height(r) - first_px).abs() > 1e-3 {
                return Ok(Variant::Null);
            }
        }
        if custom_count < range.height() && (sh.default_row_height - first_px).abs() > 1e-3 {
            return Ok(Variant::Null);
        }
        Ok(Variant::Double(f64::from(first_px) * 3.0 / 4.0))
    }

    /// Sets `Range.RowHeight` in points (0..=409.5) across all rows spanned by `range`.
    pub(super) fn write_row_height(&mut self, sheet_uid: u64, range: RangeRef, value: Variant) -> Result<(), VbaError> {
        let pts = value.to_f64()?;
        if !pts.is_finite() || !(0.0..=409.5).contains(&pts) {
            return Err(runtime_err(1004, "RowHeight must be between 0 and 409.5 points"));
        }
        if u64::from(range.height()) > MAX_VBA_RANGE_CELLS {
            return Err(runtime_err(7, "too many rows for RowHeight assignment"));
        }
        let px = (pts * 4.0 / 3.0) as f32;
        let si = self.sheet_index_for_uid(sheet_uid)?;
        let sh = self.wb.sheet_mut(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        for r in range.start.row..=range.end.row {
            let entry = sh.rows.entry(r).or_default();
            entry.size = Some(px);
            entry.hidden = px == 0.0;
            entry.custom = true;
        }
        self.structural = true;
        self.had_structural = true;
        Ok(())
    }

    /// Reads `Range.ColumnWidth` in Excel character units (`Null` if columns differ).
    pub(super) fn read_column_width(&self, sheet_uid: u64, range: RangeRef) -> Result<Variant, VbaError> {
        let si = self.sheet_index_for_uid(sheet_uid)?;
        let sh = self.wb.sheet(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        let first_px = sh.col_width(range.start.col);
        if range.width() == 1 {
            return Ok(Variant::Double(points_to_chars(f64::from(first_px))));
        }
        let mut custom_count: u32 = 0;
        for (&c, _) in sh.cols.range(range.start.col..=range.end.col) {
            custom_count += 1;
            if (sh.col_width(c) - first_px).abs() > 1e-3 {
                return Ok(Variant::Null);
            }
        }
        if custom_count < range.width() && (sh.default_col_width - first_px).abs() > 1e-3 {
            return Ok(Variant::Null);
        }
        Ok(Variant::Double(points_to_chars(f64::from(first_px))))
    }

    /// Sets `Range.ColumnWidth` in Excel character units (0..=255) across all columns in `range`.
    pub(super) fn write_column_width(&mut self, sheet_uid: u64, range: RangeRef, value: Variant) -> Result<(), VbaError> {
        let chars = value.to_f64()?;
        if !chars.is_finite() || !(0.0..=255.0).contains(&chars) {
            return Err(runtime_err(1004, "ColumnWidth must be between 0 and 255 characters"));
        }
        let px = crate::cmd::format::chars_to_points(chars) as f32;
        let si = self.sheet_index_for_uid(sheet_uid)?;
        let sh = self.wb.sheet_mut(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        for c in range.start.col..=range.end.col {
            let entry = sh.cols.entry(c).or_default();
            entry.set_size(Some(px));
            entry.hidden = px == 0.0;
            entry.custom = true;
        }
        Ok(())
    }

    /// Implements `Range.Find(What, [After], [LookIn], [LookAt], [SearchOrder], [SearchDirection], [MatchCase])`.
    ///
    /// Performs a case-insensitive (or `MatchCase`-sensitive) value search across populated cells in
    /// `range`, returning a 1x1 `Range` handle for the first match or `ObjectHandle::NOTHING`.
    pub(super) fn range_find(&mut self, sheet_uid: u64, range: RangeRef, args: &[Variant]) -> Result<Variant, VbaError> {
        let what_raw = args.first().ok_or_else(|| runtime_err(450, "Range.Find requires a What argument"))?.clone();
        let what = self.unwrap_object_value(what_raw)?.to_vba_string()?;
        let after = parse_find_after(self, args.get(1), range);
        let whole_cell = match args.get(3) {
            Some(v) if !matches!(v, Variant::Empty | Variant::Null) => v.to_i64()? == 1,
            _ => false,
        };
        let match_case = match args.get(6) {
            Some(v) if !matches!(v, Variant::Empty | Variant::Null) => v.to_bool()?,
            _ => false,
        };

        let si = self.sheet_index_for_uid(sheet_uid)?;
        self.maybe_recalc_before_read(si, range);
        let sh = self.wb.sheet(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;

        let found = find_matching_cell(sh, range, after, &what, whole_cell, match_case);
        match found {
            Some(cell) => Ok(Variant::Object(self.push_obj(HostObj::Range { sheet_uid, range: RangeRef::cell(cell) }))),
            None => Ok(Variant::Object(ObjectHandle::NOTHING)),
        }
    }

    /// Implements single-key `Range.Sort(Key1, Order1, ..., Header)`.
    ///
    /// Supports both standard positional arguments (`Header` at index 7) and compacted named-arg
    /// calls (`Key1:=..., Order1:=..., Header:=...` where `Header` arrives at index 2).
    pub(super) fn range_sort(&mut self, sheet_uid: u64, range: RangeRef, args: &[Variant]) -> Result<Variant, VbaError> {
        let key_col = resolve_sort_key_col(self, range, args.first())?;
        let descending = parse_sort_order(args.get(1))?;
        let has_header = parse_sort_header(args)?;

        let si = self.sheet_index_for_uid(sheet_uid)?;
        self.maybe_recalc_before_read(si, range);

        let effective = match self.wb.sheet(si).and_then(Sheet::used_range) {
            Some(used) if range.is_full_rows() || range.is_full_cols() => match range.intersection(&used) {
                Some(inter) => inter,
                None => return Ok(Variant::Bool(true)),
            },
            _ => range,
        };
        let body = if has_header && effective.height() > 1 {
            RangeRef::new(CellRef::new(effective.start.row + 1, effective.start.col), effective.end)
        } else {
            effective
        };
        if body.height() <= 1 {
            return Ok(Variant::Bool(true));
        }
        if body.count() > MAX_VBA_RANGE_CELLS {
            return Err(runtime_err(7, "range too large for Range.Sort"));
        }

        self.apply_row_sort(si, body, key_col, descending)?;
        Ok(Variant::Bool(true))
    }

    fn apply_row_sort(&mut self, si: usize, body: RangeRef, key_col: u32, descending: bool) -> Result<(), VbaError> {
        let height = body.height() as usize;
        let width = body.width() as usize;
        let mut rows: Vec<(u32, Value, Vec<Option<Cell>>)> = Vec::with_capacity(height);
        {
            let sh = self.wb.sheet(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
            for r in body.start.row..=body.end.row {
                let key_val = sh.value(CellRef::new(r, key_col));
                let mut cells = Vec::with_capacity(width);
                for c in body.start.col..=body.end.col {
                    cells.push(sh.cell(CellRef::new(r, c)).cloned());
                }
                rows.push((r, key_val, cells));
            }
        }

        rows.sort_by(|a, b| compare_sort_values(&a.1, &b.1, descending));

        {
            let sh = self.wb.sheet_mut(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
            for (offset, (src_row, _, cells)) in rows.into_iter().enumerate() {
                let dst_row = body.start.row + offset as u32;
                let row_shift = i64::from(dst_row) - i64::from(src_row);
                for (dc, cell_opt) in cells.into_iter().enumerate() {
                    let dst = CellRef::new(dst_row, body.start.col + dc as u32);
                    match shift_cell_row(cell_opt, row_shift) {
                        Some(cell) => sh.set_cell(dst, cell),
                        None => {
                            sh.remove_cell(dst);
                        }
                    }
                }
            }
        }
        for c in body.iter() {
            self.mark_dirty(si, c);
        }
        Ok(())
    }
}

fn parse_find_after(host: &EngineVbaHost<'_>, arg: Option<&Variant>, range: RangeRef) -> Option<CellRef> {
    let Variant::Object(handle) = arg? else { return None };
    let HostObj::Range { range: after_r, .. } = host.get_obj(*handle)? else { return None };
    range.contains(after_r.start).then_some(after_r.start)
}

fn find_matching_cell(
    sh: &Sheet,
    range: RangeRef,
    after: Option<CellRef>,
    what: &str,
    whole_cell: bool,
    match_case: bool,
) -> Option<CellRef> {
    let used = sh.used_range().and_then(|u| range.intersection(&u))?;
    let needle = if match_case { what.to_string() } else { what.to_lowercase() };

    let mut candidates: Vec<CellRef> = sh.cells.iter_range(used).map(|(c, _)| c).collect();
    if !sh.spill.is_empty() {
        for &c in sh.spill.keys() {
            if used.contains(c) && sh.cell(c).is_none() {
                candidates.push(c);
            }
        }
    }
    candidates.sort_by_key(|c| (c.row, c.col));

    let pivot = after.map_or(0, |a| candidates.partition_point(|c| (c.row, c.col) <= (a.row, a.col)));
    let ordered = candidates[pivot..].iter().chain(candidates[..pivot].iter());
    for &c in ordered {
        let val = sh.value(c);
        if val.is_empty() {
            continue;
        }
        let text = cell_value_to_variant(&val).to_vba_string().unwrap_or_default();
        if text_matches(&text, &needle, whole_cell, match_case) {
            return Some(c);
        }
    }
    None
}

fn text_matches(haystack: &str, needle: &str, whole_cell: bool, match_case: bool) -> bool {
    if match_case {
        if whole_cell { haystack == needle } else { haystack.contains(needle) }
    } else {
        let lower = haystack.to_lowercase();
        if whole_cell { lower == needle } else { lower.contains(needle) }
    }
}

fn resolve_sort_key_col(host: &EngineVbaHost<'_>, range: RangeRef, arg: Option<&Variant>) -> Result<u32, VbaError> {
    let Some(arg) = arg else { return Ok(range.start.col) };
    match arg {
        Variant::Empty | Variant::Null => Ok(range.start.col),
        Variant::Object(handle) if *handle != ObjectHandle::NOTHING => match host.get_obj(*handle) {
            Some(HostObj::Range { range: kr, .. }) => Ok(kr.start.col.clamp(range.start.col, range.end.col)),
            _ => Err(runtime_err(1004, "Range.Sort Key1 must be a Range")),
        },
        Variant::String(s) => match RangeRef::parse(s.trim()) {
            Some(kr) => Ok(kr.start.col.clamp(range.start.col, range.end.col)),
            None => Err(runtime_err(1004, format!("invalid Range.Sort Key1 `{s}`"))),
        },
        _ => Err(runtime_err(1004, "Range.Sort Key1 must be a Range")),
    }
}

fn parse_sort_order(arg: Option<&Variant>) -> Result<bool, VbaError> {
    match arg {
        None | Some(Variant::Empty | Variant::Null) => Ok(false),
        Some(v) => match v.to_i64()? {
            XL_ASCENDING => Ok(false),
            XL_DESCENDING => Ok(true),
            other => Err(runtime_err(1004, format!("invalid Range.Sort Order1 value {other}"))),
        },
    }
}

fn parse_sort_header(args: &[Variant]) -> Result<bool, VbaError> {
    let raw = match args.get(7) {
        Some(v) if !matches!(v, Variant::Empty | Variant::Null) => Some(v),
        _ => match args.get(2) {
            Some(v) if !matches!(v, Variant::Empty | Variant::Null | Variant::Object(_)) => Some(v),
            _ => None,
        },
    };
    match raw {
        None => Ok(false),
        Some(v) => match v.to_i64()? {
            XL_YES => Ok(true),
            XL_NO | XL_GUESS => Ok(false),
            other => Err(runtime_err(1004, format!("invalid Range.Sort Header value {other}"))),
        },
    }
}

/// Excel sort comparison: blanks always sort last regardless of direction; non-empty values sort
/// as Numbers < Text (case-insensitive) < Booleans < Errors.
fn compare_sort_values(a: &Value, b: &Value, descending: bool) -> Ordering {
    match (a.is_empty(), b.is_empty()) {
        (true, true) => return Ordering::Equal,
        (true, false) => return Ordering::Greater,
        (false, true) => return Ordering::Less,
        (false, false) => {}
    }
    let ord = sort_rank(a).cmp(&sort_rank(b)).then_with(|| match (a, b) {
        (Value::Number(x), Value::Number(y)) => x.total_cmp(y),
        (Value::Text(x), Value::Text(y)) => cmp_ignore_case(x, y),
        (Value::Bool(x), Value::Bool(y)) => x.cmp(y),
        (Value::Error(x), Value::Error(y)) => x.code().cmp(&y.code()),
        _ => Ordering::Equal,
    });
    if descending { ord.reverse() } else { ord }
}

fn sort_rank(v: &Value) -> u8 {
    match v {
        Value::Number(_) => 0,
        Value::Text(_) => 1,
        Value::Bool(_) => 2,
        Value::Error(_) => 3,
        Value::Array(_) => 4,
        Value::Empty => 5,
    }
}

fn cmp_ignore_case(a: &str, b: &str) -> Ordering {
    a.to_lowercase().cmp(&b.to_lowercase()).then_with(|| a.cmp(b))
}

fn shift_cell_row(cell_opt: Option<Cell>, row_shift: i64) -> Option<Cell> {
    let mut cell = cell_opt?;
    if row_shift != 0
        && let Some(f) = &cell.formula
        && let Some(expr) = f.expr()
    {
        let shifted = gridcraft_formula::adjust::shift_relative(expr, row_shift, 0);
        cell.formula = Some(Arc::new(Formula::from_expr(shifted)));
    }
    Some(cell)
}
