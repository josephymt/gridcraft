//! Range, Rows, Columns, Interior, and Font object operations for [`EngineVbaHost`].

use std::collections::HashMap;

use gridcraft_core::{CellError, CellRef, MAX_COLS, MAX_ROWS, RangeRef, Value, col_to_letters, letters_to_col, split_sheet};
use gridcraft_model::{CalcMode, Cell, Color, Fill, Formula, NumFmt, PatternType, Sheet, StyleId, Theme};
use gridcraft_vba::{ObjectHandle, Variant, VbaArray, VbaError};

use super::{EngineVbaHost, HostObj, XL_DOWN, XL_NONE, XL_TO_LEFT, XL_TO_RIGHT, XL_UP};

/// Maximum number of cells materialized in a single VBA range read/write/format operation.
pub(super) const MAX_VBA_RANGE_CELLS: u64 = 1_000_000;

/// Converts a VBA `RGB(r, g, b)` integer (`0x00BBGGRR`, Windows COLORREF) to a model [`Color`].
pub fn vba_rgb_to_color(vba_rgb: u32) -> Color {
    let r = (vba_rgb & 0xFF) as u8;
    let g = ((vba_rgb >> 8) & 0xFF) as u8;
    let b = ((vba_rgb >> 16) & 0xFF) as u8;
    Color::rgb(r, g, b)
}

/// Converts a model [`Color`] to a VBA `RGB(r, g, b)` integer (`0x00BBGGRR`, Windows COLORREF).
pub fn color_to_vba_rgb(color: Color, theme: &Theme, default: [u8; 3]) -> i64 {
    let [r, g, b] = color.resolve(theme).unwrap_or(default);
    i64::from(r) | (i64::from(g) << 8) | (i64::from(b) << 16)
}

/// Converts a spreadsheet cell [`Value`] into a VBA [`Variant`].
pub fn cell_value_to_variant(v: &Value) -> Variant {
    match v {
        Value::Empty => Variant::Empty,
        Value::Bool(b) => Variant::Bool(*b),
        Value::Number(n) => Variant::Double(*n),
        Value::Text(s) => Variant::String(s.to_string()),
        Value::Error(e) => Variant::Error(e.code()),
        Value::Array(arr) => {
            let bounds = vec![(1, arr.rows as i64), (1, arr.cols as i64)];
            let data = arr.data.iter().map(cell_value_to_variant).collect();
            VbaArray::with_bounds(bounds, data).map_or(Variant::Error(3), Variant::Array)
        }
    }
}

/// Converts a scalar VBA [`Variant`] into a spreadsheet cell [`Value`].
pub fn variant_to_cell_value(v: &Variant) -> Value {
    match v {
        Variant::Empty | Variant::Null => Value::Empty,
        Variant::Bool(b) => Value::Bool(*b),
        Variant::Int(i) => Value::number(*i as f64),
        Variant::Double(d) | Variant::Date(d) => {
            if d.is_finite() {
                Value::number(*d)
            } else {
                Value::Error(CellError::Num)
            }
        }
        Variant::String(s) => {
            if s.is_empty() {
                Value::Empty
            } else {
                gridcraft_core::cap_value(Value::text(s.as_str()))
            }
        }
        Variant::Error(code) => Value::Error(error_from_code(*code)),
        Variant::Array(_) | Variant::Object(_) => Value::Error(CellError::Value),
    }
}

pub(super) fn error_from_code(code: u32) -> CellError {
    match code {
        1 | 2000 => CellError::Null,
        2 | 11 | 2007 => CellError::Div0,
        3 | 2015 => CellError::Value,
        4 | 2023 => CellError::Ref,
        5 | 2029 => CellError::Name,
        6 | 2036 => CellError::Num,
        7 | 2042 => CellError::NA,
        8 => CellError::GettingData,
        9 => CellError::Spill,
        14 => CellError::Calc,
        15 => CellError::Circ,
        _ => CellError::Value,
    }
}

fn runtime_err(number: u32, message: impl Into<String>) -> VbaError {
    VbaError::Runtime { number, message: message.into() }
}

/// Formats a single cell coordinate with optional `$` markers (`"$A$1"`).
pub(super) fn format_cell_address(c: CellRef, row_abs: bool, col_abs: bool) -> String {
    let ca = if col_abs { "$" } else { "" };
    let ra = if row_abs { "$" } else { "" };
    format!("{ca}{}{ra}{}", col_to_letters(c.col), c.row + 1)
}

/// Formats a [`RangeRef`] in Excel VBA `.Address` notation (`"$A$1"` or `"$A$1:$B$2"`).
pub(super) fn format_range_address(range: RangeRef, row_abs: bool, col_abs: bool) -> String {
    if range.is_full_rows() && !range.is_full_cols() {
        let ra = if row_abs { "$" } else { "" };
        return format!("{ra}{}:{ra}{}", range.start.row + 1, range.end.row + 1);
    }
    if range.is_full_cols() && !range.is_full_rows() {
        let ca = if col_abs { "$" } else { "" };
        return format!("{ca}{}:{ca}{}", col_to_letters(range.start.col), col_to_letters(range.end.col));
    }
    if range.is_single() {
        format_cell_address(range.start, row_abs, col_abs)
    } else {
        format!("{}:{}", format_cell_address(range.start, row_abs, col_abs), format_cell_address(range.end, row_abs, col_abs))
    }
}

/// Resolves a column argument from either a 1-based integer (`3`) or column letters (`"C"`).
pub(super) fn parse_col_index(v: &Variant) -> Result<u32, VbaError> {
    if let Variant::String(s) = v {
        let trimmed = s.trim();
        if let Some(col) = letters_to_col(trimmed) {
            return Ok(col);
        }
    }
    let idx = v.to_i64()?;
    if idx < 1 || idx > i64::from(MAX_COLS) {
        return Err(runtime_err(1004, format!("column index {idx} out of range")));
    }
    Ok((idx - 1) as u32)
}

/// Resolves a 1-based row index.
pub(super) fn parse_row_index(v: &Variant) -> Result<u32, VbaError> {
    let idx = v.to_i64()?;
    if idx < 1 || idx > i64::from(MAX_ROWS) {
        return Err(runtime_err(1004, format!("row index {idx} out of range")));
    }
    Ok((idx - 1) as u32)
}

/// Parses a worksheet `Rows(arg)` argument (`2`, `"2:4"`, `"2"`).
pub(super) fn parse_sheet_rows_arg(v: &Variant) -> Result<RangeRef, VbaError> {
    if let Variant::String(s) = v {
        let trimmed = s.trim();
        if let Some(r) = RangeRef::parse(trimmed) {
            return Ok(RangeRef::rows(r.start.row, r.end.row));
        }
        if let Ok(row_1) = trimmed.parse::<u32>()
            && (1..=MAX_ROWS).contains(&row_1)
        {
            return Ok(RangeRef::rows(row_1 - 1, row_1 - 1));
        }
    }
    let r = parse_row_index(v)?;
    Ok(RangeRef::rows(r, r))
}

/// Parses a worksheet `Columns(arg)` argument (`2`, `"B"`, `"B:D"`).
pub(super) fn parse_sheet_cols_arg(v: &Variant) -> Result<RangeRef, VbaError> {
    if let Variant::String(s) = v {
        let trimmed = s.trim();
        if let Some(r) = RangeRef::parse(trimmed) {
            return Ok(RangeRef::cols(r.start.col, r.end.col));
        }
        if let Some(col) = letters_to_col(trimmed) {
            return Ok(RangeRef::cols(col, col));
        }
    }
    let c = parse_col_index(v)?;
    Ok(RangeRef::cols(c, c))
}

/// Computes Excel's `Range.End(dir)` target cell with O(1) skipping over empty bands.
pub(super) fn jump_end(sheet: &Sheet, from: CellRef, dir: i64) -> Result<CellRef, VbaError> {
    let (dr, dc): (i64, i64) = match dir {
        XL_DOWN => (1, 0),
        XL_UP => (-1, 0),
        XL_TO_LEFT => (0, -1),
        XL_TO_RIGHT => (0, 1),
        _ => return Err(runtime_err(1004, format!("invalid End direction {dir}"))),
    };
    let filled = |c: CellRef| sheet.cell(c).is_some_and(Cell::has_content) || sheet.spill.get(&c).is_some_and(|v| !v.is_empty());
    let Some(mut cur) = from.offset(dr, dc) else { return Ok(from) };
    if filled(from) && filled(cur) {
        while let Some(next) = cur.offset(dr, dc) {
            if !filled(next) {
                break;
            }
            cur = next;
        }
        return Ok(cur);
    }
    let used = sheet.used_range();
    // Fast-jump across empty outer regions before scanning within the used range.
    if let Some(u) = used {
        if dr < 0 && cur.row > u.end.row {
            cur = CellRef::new(u.end.row, cur.col);
        } else if dr > 0 && cur.row < u.start.row {
            cur = CellRef::new(u.start.row, cur.col);
        } else if dc < 0 && cur.col > u.end.col {
            cur = CellRef::new(cur.row, u.end.col);
        } else if dc > 0 && cur.col < u.start.col {
            cur = CellRef::new(cur.row, u.start.col);
        }
    }
    loop {
        if filled(cur) {
            return Ok(cur);
        }
        let beyond = match used {
            Some(u) => {
                (dr > 0 && cur.row > u.end.row)
                    || (dc > 0 && cur.col > u.end.col)
                    || (dr < 0 && cur.row < u.start.row)
                    || (dc < 0 && cur.col < u.start.col)
            }
            None => true,
        };
        if beyond {
            return Ok(edge_cell(cur, dr, dc));
        }
        match cur.offset(dr, dc) {
            Some(next) => cur = next,
            None => return Ok(cur),
        }
    }
}

fn edge_cell(cur: CellRef, dr: i64, dc: i64) -> CellRef {
    let r = if dr > 0 {
        MAX_ROWS - 1
    } else if dr < 0 {
        0
    } else {
        cur.row
    };
    let c = if dc > 0 {
        MAX_COLS - 1
    } else if dc < 0 {
        0
    } else {
        cur.col
    };
    CellRef::new(r, c)
}

impl EngineVbaHost<'_> {
    /// Resolves a `Range(arg1 [, arg2])` call with optional parent (`Worksheet` or `Range`).
    pub(super) fn resolve_range(&mut self, parent: Option<ObjectHandle>, arg1: &Variant, arg2: Option<&Variant>) -> Result<ObjectHandle, VbaError> {
        let base_range = parent.and_then(|h| self.get_obj(h)).and_then(|o| match o {
            HostObj::Range { range, .. } => Some(*range),
            _ => None,
        });
        let default_uid = self.resolve_sheet_uid(parent)?;
        let (uid1, r1) = self.resolve_single_range_arg(default_uid, arg1, base_range)?;
        let (final_uid, final_range) = if let Some(a2) = arg2 {
            let (uid2, r2) = self.resolve_single_range_arg(uid1, a2, base_range)?;
            if uid2 != uid1 {
                return Err(runtime_err(1004, "Range endpoints must be on the same worksheet"));
            }
            (uid1, r1.union(&r2))
        } else {
            (uid1, r1)
        };
        Ok(self.push_obj(HostObj::Range { sheet_uid: final_uid, range: final_range }))
    }

    fn resolve_single_range_arg(
        &self,
        default_uid: u64,
        arg: &Variant,
        base_range: Option<RangeRef>,
    ) -> Result<(u64, RangeRef), VbaError> {
        if let Variant::Object(h) = arg {
            return match self.get_obj(*h) {
                Some(HostObj::Range { sheet_uid, range }) => Ok((*sheet_uid, *range)),
                _ => Err(runtime_err(1004, "expected Range object")),
            };
        }
        let text = arg.to_vba_string()?;
        let trimmed = text.trim();
        let (sheet_part, body) = split_sheet(trimmed);
        let target_uid = if let Some(ref sh_name) = sheet_part {
            let si = self.wb.sheet_index(sh_name).ok_or_else(|| runtime_err(9, format!("worksheet `{sh_name}` not found")))?;
            self.sheet_uid_at(si)?
        } else {
            default_uid
        };
        if let Some(parsed) = RangeRef::parse(body) {
            let adjusted = match base_range {
                Some(base) if sheet_part.is_none() => offset_range(parsed, i64::from(base.start.row), i64::from(base.start.col))?,
                _ => parsed,
            };
            return Ok((target_uid, adjusted));
        }
        let si = self.sheet_index_for_uid(target_uid)?;
        if let Some(areas) = self.wb.reference_areas(si, trimmed)
            && let Some(&(ref_si, ref_range)) = areas.first()
        {
            return Ok((self.sheet_uid_at(ref_si)?, ref_range));
        }
        Err(runtime_err(1004, format!("invalid range address `{trimmed}`")))
    }

    /// Resolves `Cells([row [, col]])` on an optional parent (`Worksheet`, `Range`, etc.).
    pub(super) fn resolve_cells(
        &mut self,
        parent: Option<ObjectHandle>,
        row: Option<&Variant>,
        col: Option<&Variant>,
    ) -> Result<ObjectHandle, VbaError> {
        let base = parent.and_then(|h| self.get_obj(h)).and_then(|o| match o {
            HostObj::Range { range, .. } => Some(*range),
            _ => None,
        });
        let sheet_uid = self.resolve_sheet_uid(parent)?;
        let (None, None) = (row, col) else {
            return self.resolve_indexed_cell(sheet_uid, base, row, col);
        };
        let range = base.unwrap_or_else(RangeRef::all);
        Ok(self.push_obj(HostObj::Range { sheet_uid, range }))
    }

    fn resolve_indexed_cell(
        &mut self,
        sheet_uid: u64,
        base: Option<RangeRef>,
        row: Option<&Variant>,
        col: Option<&Variant>,
    ) -> Result<ObjectHandle, VbaError> {
        let anchor = base.map_or(CellRef::new(0, 0), |b| b.start);
        // Single-argument linear cell index inside a Range (e.g., `rng.Cells(3)`).
        if let (Some(r_arg), None) = (row, col)
            && let Some(b) = base
        {
            let idx = r_arg.to_i64()?;
            if idx < 1 {
                return Err(runtime_err(1004, "Cells index must be >= 1"));
            }
            let zero = (idx - 1) as u64;
            let width = u64::from(b.width()).max(1);
            let dr = (zero / width) as i64;
            let dc = (zero % width) as i64;
            let target = b.start.offset(dr, dc).ok_or_else(|| runtime_err(1004, "Cells index out of bounds"))?;
            return Ok(self.push_obj(HostObj::Range { sheet_uid, range: RangeRef::cell(target) }));
        }
        let r = match row {
            Some(v) if !matches!(v, Variant::Empty) => i64::from(parse_row_index(v)?),
            _ => 0,
        };
        let c = match col {
            Some(v) if !matches!(v, Variant::Empty) => i64::from(parse_col_index(v)?),
            _ => 0,
        };
        let cell = anchor.offset(r, c).ok_or_else(|| runtime_err(1004, "Cells coordinate out of sheet bounds"))?;
        Ok(self.push_obj(HostObj::Range { sheet_uid, range: RangeRef::cell(cell) }))
    }

    pub(super) fn get_range_prop(&mut self, sheet_uid: u64, range: RangeRef, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
        match member {
            "value" | "value2" => self.read_range_value(sheet_uid, range),
            "formula" => self.read_range_formula(sheet_uid, range),
            "formular1c1" => self.read_range_formula_r1c1(sheet_uid, range),
            "hasformula" => self.read_range_has_formula(sheet_uid, range),
            "text" => self.read_range_text(sheet_uid, range),
            "numberformat" => self.read_number_format(sheet_uid, range),
            "rowheight" => self.read_row_height(sheet_uid, range),
            "columnwidth" => self.read_column_width(sheet_uid, range),
            "row" => Ok(Variant::Int(i64::from(range.start.row) + 1)),
            "column" => Ok(Variant::Int(i64::from(range.start.col) + 1)),
            "count" => Ok(Variant::Int(range.count() as i64)),
            "address" => {
                let row_abs = args.first().map(Variant::to_bool).transpose()?.unwrap_or(true);
                let col_abs = args.get(1).map(Variant::to_bool).transpose()?.unwrap_or(true);
                Ok(Variant::String(format_range_address(range, row_abs, col_abs)))
            }
            "rows" => self.range_rows_prop(sheet_uid, range, args),
            "columns" => self.range_cols_prop(sheet_uid, range, args),
            "entirerow" => {
                let rows = RangeRef::rows(range.start.row, range.end.row);
                Ok(Variant::Object(self.push_obj(HostObj::Range { sheet_uid, range: rows })))
            }
            "entirecolumn" => {
                let cols = RangeRef::cols(range.start.col, range.end.col);
                Ok(Variant::Object(self.push_obj(HostObj::Range { sheet_uid, range: cols })))
            }
            "offset" => self.range_offset(sheet_uid, range, args),
            "resize" => self.range_resize(sheet_uid, range, args),
            "end" => self.range_end(sheet_uid, range, args),
            "interior" => Ok(Variant::Object(self.push_obj(HostObj::Interior { sheet_uid, range }))),
            "font" => Ok(Variant::Object(self.push_obj(HostObj::Font { sheet_uid, range }))),
            "currentregion" => {
                let si = self.sheet_index_for_uid(sheet_uid)?;
                let sh = self.wb.sheet(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
                let cr = crate::selection::current_region(sh, range.start);
                Ok(Variant::Object(self.push_obj(HostObj::Range { sheet_uid, range: cr })))
            }
            "worksheet" | "parent" => Ok(Variant::Object(self.push_obj(HostObj::Worksheet(sheet_uid)))),
            "item" => {
                let h = self.resolve_indexed_cell(sheet_uid, Some(range), args.first(), args.get(1))?;
                Ok(Variant::Object(h))
            }
            _ => Err(VbaError::HostUnsupported(format!("Range.{member} not supported"))),
        }
    }

    pub(super) fn set_range_prop(
        &mut self,
        handle: ObjectHandle,
        sheet_uid: u64,
        range: RangeRef,
        member: &str,
        args: &[Variant],
        value: Variant,
    ) -> Result<(), VbaError> {
        match member {
            "value" | "value2" => self.write_range_value(sheet_uid, range, value),
            "formula" => self.write_range_formula(sheet_uid, range, value),
            "formular1c1" => self.write_range_formula_r1c1(sheet_uid, range, value),
            "numberformat" => self.write_number_format(sheet_uid, range, value),
            "rowheight" => self.write_row_height(sheet_uid, range, value),
            "columnwidth" => self.write_column_width(sheet_uid, range, value),
            "range" => {
                let first = args.first().ok_or_else(|| runtime_err(450, "Range requires an address"))?;
                let sub = self.resolve_range(Some(handle), first, args.get(1))?;
                self.set_handle_value(sub, value)
            }
            "cells" => {
                let sub = self.resolve_cells(Some(handle), args.first(), args.get(1))?;
                self.set_handle_value(sub, value)
            }
            "offset" | "resize" | "rows" | "columns" | "entirerow" | "entirecolumn" | "end" | "item" => {
                let Variant::Object(sub) = self.get_range_prop(sheet_uid, range, member, args)? else {
                    return Err(runtime_err(424, "expected Range object"));
                };
                self.set_handle_value(sub, value)
            }
            _ => Err(VbaError::HostUnsupported(format!("Range.{member} assignment not supported"))),
        }
    }

    pub(super) fn call_range_method(&mut self, sheet_uid: u64, range: RangeRef, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
        match member {
            "clearcontents" => {
                self.range_clear_contents(sheet_uid, range)?;
                Ok(Variant::Empty)
            }
            "clear" => {
                self.range_clear_all(sheet_uid, range)?;
                Ok(Variant::Empty)
            }
            "clearformats" => {
                self.range_clear_formats(sheet_uid, range)?;
                Ok(Variant::Empty)
            }
            "copy" => {
                self.range_copy(sheet_uid, range, args)?;
                Ok(Variant::Empty)
            }
            "find" => self.range_find(sheet_uid, range, args),
            "sort" => self.range_sort(sheet_uid, range, args),
            "select" | "activate" => {
                let si = self.sheet_index_for_uid(sheet_uid)?;
                self.active_sheet = si;
                self.wb.set_active_sheet(si);
                self.active_cell = range.start;
                self.selection_range = range;
                Ok(Variant::Empty)
            }
            "calculate" => {
                self.recalculate_now();
                Ok(Variant::Empty)
            }
            _ => Err(VbaError::HostUnsupported(format!("Range.{member} method not supported"))),
        }
    }

    pub(super) fn set_handle_value(&mut self, handle: ObjectHandle, value: Variant) -> Result<(), VbaError> {
        let Some(HostObj::Range { sheet_uid, range }) = self.get_obj(handle).copied() else {
            return Err(runtime_err(424, "expected Range object"));
        };
        self.write_range_value(sheet_uid, range, value)
    }

    fn read_range_value(&mut self, sheet_uid: u64, range: RangeRef) -> Result<Variant, VbaError> {
        let si = self.sheet_index_for_uid(sheet_uid)?;
        self.maybe_recalc_before_read(si, range);
        let sh = self.wb.sheet(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        if range.is_single() {
            return Ok(cell_value_to_variant(&sh.value(range.start)));
        }
        if range.count() > MAX_VBA_RANGE_CELLS {
            return Err(runtime_err(7, "range too large for VBA Value read"));
        }
        let rows = range.height() as usize;
        let cols = range.width() as usize;
        let mut data = Vec::with_capacity(rows * cols);
        for c in range.iter() {
            data.push(cell_value_to_variant(&sh.value(c)));
        }
        Ok(Variant::Array(VbaArray::with_bounds(vec![(1, rows as i64), (1, cols as i64)], data)?))
    }

    fn write_range_value(&mut self, sheet_uid: u64, range: RangeRef, value: Variant) -> Result<(), VbaError> {
        let resolved = self.unwrap_object_value(value)?;
        let si = self.sheet_index_for_uid(sheet_uid)?;
        if range.count() > MAX_VBA_RANGE_CELLS {
            return Err(runtime_err(7, "range too large for VBA Value assignment"));
        }
        match resolved {
            Variant::Array(arr) => self.write_array_to_range(si, range, &arr),
            scalar => {
                let cell_val = variant_to_cell_value(&scalar);
                for c in range.iter() {
                    self.write_single_cell_value(si, c, cell_val.clone())?;
                }
                Ok(())
            }
        }
    }

    pub(super) fn unwrap_object_value(&mut self, value: Variant) -> Result<Variant, VbaError> {
        match value {
            Variant::Object(h) if h != ObjectHandle::NOTHING => {
                if let Some(HostObj::Range { sheet_uid, range }) = self.get_obj(h).copied() {
                    return self.read_range_value(sheet_uid, range);
                }
                Ok(Variant::Object(h))
            }
            other => Ok(other),
        }
    }

    fn write_array_to_range(&mut self, si: usize, range: RangeRef, arr: &VbaArray) -> Result<(), VbaError> {
        match *arr.bounds.as_slice() {
            [(lo, hi)] => {
                for r in range.start.row..=range.end.row {
                    for (dc, c) in (range.start.col..=range.end.col).enumerate() {
                        let idx = lo + dc as i64;
                        let val = if idx <= hi {
                            arr.get(&[idx]).map(variant_to_cell_value).unwrap_or(Value::Error(CellError::NA))
                        } else {
                            Value::Error(CellError::NA)
                        };
                        self.write_single_cell_value(si, CellRef::new(r, c), val)?;
                    }
                }
                Ok(())
            }
            [(r_lo, r_hi), (c_lo, c_hi)] => {
                for (dr, r) in (range.start.row..=range.end.row).enumerate() {
                    for (dc, c) in (range.start.col..=range.end.col).enumerate() {
                        let ri = r_lo + dr as i64;
                        let ci = c_lo + dc as i64;
                        let val = if ri <= r_hi && ci <= c_hi {
                            arr.get(&[ri, ci]).map(variant_to_cell_value).unwrap_or(Value::Error(CellError::NA))
                        } else {
                            Value::Error(CellError::NA)
                        };
                        self.write_single_cell_value(si, CellRef::new(r, c), val)?;
                    }
                }
                Ok(())
            }
            _ => Err(runtime_err(13, "Range.Value requires a scalar or 1D/2D array")),
        }
    }

    fn write_single_cell_value(&mut self, si: usize, c: CellRef, val: Value) -> Result<(), VbaError> {
        let sh = self.wb.sheet_mut(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        let style = sh.style_id(c);
        if val.is_empty() && style == StyleId::DEFAULT {
            sh.remove_cell(c);
        } else {
            sh.set_cell(c, Cell::styled(val, style));
        }
        self.mark_dirty(si, c);
        Ok(())
    }

    fn read_range_formula(&self, sheet_uid: u64, range: RangeRef) -> Result<Variant, VbaError> {
        let si = self.sheet_index_for_uid(sheet_uid)?;
        let sh = self.wb.sheet(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        if range.is_single() {
            return Ok(Variant::String(cell_formula_string(sh, range.start)));
        }
        if range.count() > MAX_VBA_RANGE_CELLS {
            return Err(runtime_err(7, "range too large for VBA Formula read"));
        }
        let rows = range.height() as usize;
        let cols = range.width() as usize;
        let mut data = Vec::with_capacity(rows * cols);
        for c in range.iter() {
            data.push(Variant::String(cell_formula_string(sh, c)));
        }
        Ok(Variant::Array(VbaArray::with_bounds(vec![(1, rows as i64), (1, cols as i64)], data)?))
    }

    fn write_range_formula(&mut self, sheet_uid: u64, range: RangeRef, value: Variant) -> Result<(), VbaError> {
        let resolved = self.unwrap_object_value(value)?;
        let si = self.sheet_index_for_uid(sheet_uid)?;
        if range.count() > MAX_VBA_RANGE_CELLS {
            return Err(runtime_err(7, "range too large for VBA Formula assignment"));
        }
        if let Variant::Array(arr) = resolved {
            return self.write_formula_array(si, range, &arr);
        }
        let text = resolved.to_vba_string()?;
        let base_formula = text.starts_with('=').then(|| Formula::new(&text));
        for c in range.iter() {
            let dr = i64::from(c.row) - i64::from(range.start.row);
            let dc = i64::from(c.col) - i64::from(range.start.col);
            self.write_single_cell_formula(si, c, &text, base_formula.as_ref(), dr, dc)?;
        }
        Ok(())
    }

    fn write_formula_array(&mut self, si: usize, range: RangeRef, arr: &VbaArray) -> Result<(), VbaError> {
        let [(r_lo, r_hi), (c_lo, c_hi)] = *arr.bounds.as_slice() else {
            return Err(runtime_err(13, "Range.Formula array must be 2D"));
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
                let f = text.starts_with('=').then(|| Formula::new(&text));
                self.write_single_cell_formula(si, CellRef::new(r, c), &text, f.as_ref(), 0, 0)?;
            }
        }
        Ok(())
    }

    fn write_single_cell_formula(
        &mut self,
        si: usize,
        c: CellRef,
        text: &str,
        base_formula: Option<&Formula>,
        dr: i64,
        dc: i64,
    ) -> Result<(), VbaError> {
        let date_system = self.wb.date_system;
        let sh = self.wb.sheet_mut(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        let style = sh.style_id(c);
        if let Some(f) = base_formula {
            let formula = if (dr != 0 || dc != 0)
                && let Some(expr) = f.expr()
            {
                Formula::from_expr(gridcraft_formula::adjust::shift_relative(expr, dr, dc))
            } else {
                f.clone()
            };
            let mut cell = Cell::formula(formula);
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

    fn read_range_text(&mut self, sheet_uid: u64, range: RangeRef) -> Result<Variant, VbaError> {
        let si = self.sheet_index_for_uid(sheet_uid)?;
        self.maybe_recalc_before_read(si, range);
        let sh = self.wb.sheet(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        let first = crate::display::cell_text(self.wb, sh, range.start);
        if range.is_single() {
            return Ok(Variant::String(first));
        }
        if range.count() > MAX_VBA_RANGE_CELLS {
            return Ok(Variant::Null);
        }
        for c in range.iter().skip(1) {
            if crate::display::cell_text(self.wb, sh, c) != first {
                return Ok(Variant::Null);
            }
        }
        Ok(Variant::String(first))
    }

    fn read_number_format(&self, sheet_uid: u64, range: RangeRef) -> Result<Variant, VbaError> {
        let si = self.sheet_index_for_uid(sheet_uid)?;
        let sh = self.wb.sheet(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        let first = self.wb.styles.get(sh.style_id(range.start)).num_fmt.as_str().to_string();
        if range.is_single() || range.count() > MAX_VBA_RANGE_CELLS {
            return Ok(Variant::String(first));
        }
        for c in range.iter().skip(1) {
            if self.wb.styles.get(sh.style_id(c)).num_fmt.as_str() != first {
                return Ok(Variant::Null);
            }
        }
        Ok(Variant::String(first))
    }

    fn write_number_format(&mut self, sheet_uid: u64, range: RangeRef, value: Variant) -> Result<(), VbaError> {
        let code = value.to_vba_string()?;
        self.apply_style_to_range(sheet_uid, range, move |st| {
            st.num_fmt = NumFmt::new(&code);
        })
    }

    fn range_rows_prop(&mut self, sheet_uid: u64, range: RangeRef, args: &[Variant]) -> Result<Variant, VbaError> {
        if args.is_empty() {
            return Ok(Variant::Object(self.push_obj(HostObj::RangeRows { sheet_uid, range })));
        }
        let idx = args[0].to_i64()?;
        let row = sub_range_row(range, idx)?;
        Ok(Variant::Object(self.push_obj(HostObj::Range { sheet_uid, range: row })))
    }

    fn range_cols_prop(&mut self, sheet_uid: u64, range: RangeRef, args: &[Variant]) -> Result<Variant, VbaError> {
        if args.is_empty() {
            return Ok(Variant::Object(self.push_obj(HostObj::RangeCols { sheet_uid, range })));
        }
        let col = sub_range_col(range, &args[0])?;
        Ok(Variant::Object(self.push_obj(HostObj::Range { sheet_uid, range: col })))
    }

    fn range_offset(&mut self, sheet_uid: u64, range: RangeRef, args: &[Variant]) -> Result<Variant, VbaError> {
        let dr = args.first().filter(|v| !matches!(v, Variant::Empty)).map(Variant::to_i64).transpose()?.unwrap_or(0);
        let dc = args.get(1).filter(|v| !matches!(v, Variant::Empty)).map(Variant::to_i64).transpose()?.unwrap_or(0);
        let shifted = offset_range(range, dr, dc)?;
        Ok(Variant::Object(self.push_obj(HostObj::Range { sheet_uid, range: shifted })))
    }

    fn range_resize(&mut self, sheet_uid: u64, range: RangeRef, args: &[Variant]) -> Result<Variant, VbaError> {
        let rows = match args.first().filter(|v| !matches!(v, Variant::Empty)) {
            Some(v) => v.to_i64()?,
            None => i64::from(range.height()),
        };
        let cols = match args.get(1).filter(|v| !matches!(v, Variant::Empty)) {
            Some(v) => v.to_i64()?,
            None => i64::from(range.width()),
        };
        if rows < 1 || cols < 1 {
            return Err(runtime_err(1004, "Resize dimensions must be >= 1"));
        }
        let end = range.start.offset(rows - 1, cols - 1).ok_or_else(|| runtime_err(1004, "Resize exceeds sheet bounds"))?;
        Ok(Variant::Object(self.push_obj(HostObj::Range { sheet_uid, range: RangeRef::new(range.start, end) })))
    }

    fn range_end(&mut self, sheet_uid: u64, range: RangeRef, args: &[Variant]) -> Result<Variant, VbaError> {
        let dir = args.first().ok_or_else(|| runtime_err(450, "Range.End requires a direction"))?.to_i64()?;
        let si = self.sheet_index_for_uid(sheet_uid)?;
        if self.needs_recalc && self.wb.calc.mode != CalcMode::Manual {
            self.maybe_recalc_before_read(si, range);
        }
        let sh = self.wb.sheet(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        let target = jump_end(sh, range.start, dir)?;
        Ok(Variant::Object(self.push_obj(HostObj::Range { sheet_uid, range: RangeRef::cell(target) })))
    }

    fn range_clear_contents(&mut self, sheet_uid: u64, range: RangeRef) -> Result<(), VbaError> {
        let si = self.sheet_index_for_uid(sheet_uid)?;
        let coords = existing_cells_in_range(self.wb.sheet(si), range);
        {
            let sh = self.wb.sheet_mut(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
            for &c in &coords {
                let style = sh.style_id(c);
                if style == StyleId::DEFAULT {
                    sh.remove_cell(c);
                } else if let Some(mut cell) = sh.cell(c).cloned() {
                    cell.clear_content();
                    sh.set_cell(c, cell);
                }
            }
        }
        for c in coords {
            self.mark_dirty(si, c);
        }
        Ok(())
    }

    fn range_clear_all(&mut self, sheet_uid: u64, range: RangeRef) -> Result<(), VbaError> {
        let si = self.sheet_index_for_uid(sheet_uid)?;
        let coords = existing_cells_in_range(self.wb.sheet(si), range);
        {
            let sh = self.wb.sheet_mut(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
            for &c in &coords {
                sh.remove_cell(c);
            }
            sh.comments.retain(|c, _| !range.contains(*c));
            sh.hyperlinks.retain(|c, _| !range.contains(*c));
        }
        for c in coords {
            self.mark_dirty(si, c);
        }
        Ok(())
    }

    fn range_clear_formats(&mut self, sheet_uid: u64, range: RangeRef) -> Result<(), VbaError> {
        let si = self.sheet_index_for_uid(sheet_uid)?;
        let coords = existing_cells_in_range(self.wb.sheet(si), range);
        let sh = self.wb.sheet_mut(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        for c in coords {
            if let Some(mut cell) = sh.cell(c).cloned() {
                cell.style = StyleId::DEFAULT;
                if cell.is_blank() {
                    sh.remove_cell(c);
                } else {
                    sh.set_cell(c, cell);
                }
            }
        }
        Ok(())
    }

    fn range_copy(&mut self, src_sheet_uid: u64, src_range: RangeRef, args: &[Variant]) -> Result<(), VbaError> {
        let Some(Variant::Object(dest_handle)) = args.first() else {
            // Copy without destination enters copy mode in headless VBA host.
            self.cut_copy_mode = true;
            return Ok(());
        };
        let Some(HostObj::Range { sheet_uid: dst_uid, range: dst_arg }) = self.get_obj(*dest_handle).copied() else {
            return Err(runtime_err(1004, "Range.Copy destination must be a Range"));
        };
        let src_si = self.sheet_index_for_uid(src_sheet_uid)?;
        let dst_si = self.sheet_index_for_uid(dst_uid)?;
        if src_range.count() > MAX_VBA_RANGE_CELLS {
            return Err(runtime_err(7, "source range too large for Copy"));
        }
        let sh_h = src_range.height();
        let sh_w = src_range.width();
        let (target_h, target_w) = copy_target_dims(src_range, dst_arg);
        if u64::from(target_h).saturating_mul(u64::from(target_w)) > MAX_VBA_RANGE_CELLS {
            return Err(runtime_err(7, "destination range too large for Copy"));
        }
        // Snapshot source cells first so overlapping copies remain exact.
        let src_sh = self.wb.sheet(src_si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        let mut snapshot: Vec<(CellRef, Option<Cell>, StyleId)> = Vec::with_capacity(src_range.count() as usize);
        for c in src_range.iter() {
            snapshot.push((c, src_sh.cell(c).cloned(), src_sh.style_id(c)));
        }
        for dr in 0..target_h {
            for dc in 0..target_w {
                let Some(dst_c) = dst_arg.start.offset(i64::from(dr), i64::from(dc)) else {
                    return Err(runtime_err(1004, "Copy destination exceeds sheet bounds"));
                };
                let src_idx = ((dr % sh_h) as usize) * (sh_w as usize) + ((dc % sh_w) as usize);
                let Some((src_c, cell_opt, style)) = snapshot.get(src_idx) else { continue };
                let row_shift = i64::from(dst_c.row) - i64::from(src_c.row);
                let col_shift = i64::from(dst_c.col) - i64::from(src_c.col);
                let copied = build_copied_cell(cell_opt.as_ref(), *style, row_shift, col_shift);
                let dst_sh = self.wb.sheet_mut(dst_si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
                match copied {
                    Some(cell) => dst_sh.set_cell(dst_c, cell),
                    None => {
                        dst_sh.remove_cell(dst_c);
                    }
                }
                self.mark_dirty(dst_si, dst_c);
            }
        }
        Ok(())
    }

    pub(super) fn get_range_rows_prop(&mut self, sheet_uid: u64, range: RangeRef, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
        match member {
            "count" => Ok(Variant::Int(i64::from(range.height()))),
            "item" => {
                let idx = args.first().ok_or_else(|| runtime_err(450, "Rows.Item requires an index"))?.to_i64()?;
                let row = sub_range_row(range, idx)?;
                Ok(Variant::Object(self.push_obj(HostObj::Range { sheet_uid, range: row })))
            }
            "value" if args.is_empty() => {
                let count = range.height();
                if u64::from(count) > MAX_VBA_RANGE_CELLS {
                    return Err(runtime_err(7, "too many rows to iterate"));
                }
                let mut handles = Vec::with_capacity(count as usize);
                for i in 0..count {
                    let r = range.start.row + i;
                    let sub = RangeRef::new(CellRef::new(r, range.start.col), CellRef::new(r, range.end.col));
                    handles.push(Variant::Object(self.push_obj(HostObj::Range { sheet_uid, range: sub })));
                }
                Ok(Variant::Array(VbaArray::new_1d(1, handles)?))
            }
            _ => self.get_range_prop(sheet_uid, range, member, args),
        }
    }

    pub(super) fn get_range_cols_prop(&mut self, sheet_uid: u64, range: RangeRef, member: &str, args: &[Variant]) -> Result<Variant, VbaError> {
        match member {
            "count" => Ok(Variant::Int(i64::from(range.width()))),
            "item" => {
                let arg = args.first().ok_or_else(|| runtime_err(450, "Columns.Item requires an index"))?;
                let col = sub_range_col(range, arg)?;
                Ok(Variant::Object(self.push_obj(HostObj::Range { sheet_uid, range: col })))
            }
            "value" if args.is_empty() => {
                let count = range.width();
                if u64::from(count) > MAX_VBA_RANGE_CELLS {
                    return Err(runtime_err(7, "too many columns to iterate"));
                }
                let mut handles = Vec::with_capacity(count as usize);
                for i in 0..count {
                    let c = range.start.col + i;
                    let sub = RangeRef::new(CellRef::new(range.start.row, c), CellRef::new(range.end.row, c));
                    handles.push(Variant::Object(self.push_obj(HostObj::Range { sheet_uid, range: sub })));
                }
                Ok(Variant::Array(VbaArray::new_1d(1, handles)?))
            }
            _ => self.get_range_prop(sheet_uid, range, member, args),
        }
    }

    pub(super) fn get_interior_prop(&self, sheet_uid: u64, range: RangeRef, member: &str) -> Result<Variant, VbaError> {
        let si = self.sheet_index_for_uid(sheet_uid)?;
        let sh = self.wb.sheet(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        let fill = self.wb.styles.get(sh.style_id(range.start)).fill;
        match member {
            "color" => {
                if fill.pattern == PatternType::None {
                    Ok(Variant::Int(0xFF_FF_FF))
                } else {
                    Ok(Variant::Int(color_to_vba_rgb(fill.fg, &self.wb.theme, [255, 255, 255])))
                }
            }
            "pattern" | "colorindex" => {
                if fill.pattern == PatternType::None {
                    Ok(Variant::Int(XL_NONE))
                } else {
                    Ok(Variant::Int(1))
                }
            }
            _ => Err(VbaError::HostUnsupported(format!("Interior.{member} not supported"))),
        }
    }

    pub(super) fn set_interior_prop(&mut self, sheet_uid: u64, range: RangeRef, member: &str, value: Variant) -> Result<(), VbaError> {
        match member {
            "color" => {
                let raw = value.to_i64()?;
                let color = vba_rgb_to_color(raw as u32);
                self.apply_style_to_range(sheet_uid, range, move |st| {
                    st.fill = Fill::solid(color);
                })
            }
            "pattern" | "colorindex" => {
                let raw = value.to_i64()?;
                if raw == XL_NONE || raw == 0 {
                    self.apply_style_to_range(sheet_uid, range, |st| {
                        st.fill = Fill::default();
                    })
                } else {
                    Ok(())
                }
            }
            _ => Err(VbaError::HostUnsupported(format!("Interior.{member} assignment not supported"))),
        }
    }

    pub(super) fn get_font_prop(&self, sheet_uid: u64, range: RangeRef, member: &str) -> Result<Variant, VbaError> {
        let si = self.sheet_index_for_uid(sheet_uid)?;
        let sh = self.wb.sheet(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
        let font = &self.wb.styles.get(sh.style_id(range.start)).font;
        match member {
            "bold" => Ok(Variant::Bool(font.bold)),
            "italic" => Ok(Variant::Bool(font.italic)),
            "color" => Ok(Variant::Int(color_to_vba_rgb(font.color, &self.wb.theme, [0, 0, 0]))),
            "size" => Ok(Variant::Double(f64::from(font.size))),
            "name" => Ok(Variant::String(font.name.clone())),
            "strikethrough" => Ok(Variant::Bool(font.strike)),
            _ => Err(VbaError::HostUnsupported(format!("Font.{member} not supported"))),
        }
    }

    pub(super) fn set_font_prop(&mut self, sheet_uid: u64, range: RangeRef, member: &str, value: Variant) -> Result<(), VbaError> {
        match member {
            "bold" => {
                let on = value.to_bool()?;
                self.apply_style_to_range(sheet_uid, range, move |st| st.font.bold = on)
            }
            "italic" => {
                let on = value.to_bool()?;
                self.apply_style_to_range(sheet_uid, range, move |st| st.font.italic = on)
            }
            "color" => {
                let raw = value.to_i64()?;
                let color = vba_rgb_to_color(raw as u32);
                self.apply_style_to_range(sheet_uid, range, move |st| st.font.color = color)
            }
            "size" => {
                let sz = value.to_f64()?;
                if !sz.is_finite() || sz <= 0.0 {
                    return Err(runtime_err(1004, "Font.Size must be a positive number"));
                }
                let size = sz.clamp(1.0, 409.0) as f32;
                self.apply_style_to_range(sheet_uid, range, move |st| st.font.size = size)
            }
            "name" => {
                let name = value.to_vba_string()?;
                self.apply_style_to_range(sheet_uid, range, move |st| {
                    st.font.name = name.clone();
                    st.font.minor = false;
                })
            }
            "strikethrough" => {
                let on = value.to_bool()?;
                self.apply_style_to_range(sheet_uid, range, move |st| st.font.strike = on)
            }
            _ => Err(VbaError::HostUnsupported(format!("Font.{member} assignment not supported"))),
        }
    }

    fn apply_style_to_range(
        &mut self,
        sheet_uid: u64,
        range: RangeRef,
        mut f: impl FnMut(&mut gridcraft_model::Style),
    ) -> Result<(), VbaError> {
        if range.count() > MAX_VBA_RANGE_CELLS {
            return Err(runtime_err(7, "range too large for style update"));
        }
        let si = self.sheet_index_for_uid(sheet_uid)?;
        let mut cache: HashMap<StyleId, StyleId> = HashMap::new();
        for c in range.iter() {
            let old = self.wb.sheet(si).map(|sh| sh.style_id(c)).unwrap_or_default();
            let new = match cache.get(&old) {
                Some(&id) => id,
                None => {
                    let id = self.wb.styles.derive(old, |st| f(st));
                    cache.insert(old, id);
                    id
                }
            };
            let sh = self.wb.sheet_mut(si).ok_or_else(|| runtime_err(9, "worksheet not found"))?;
            sh.set_style(c, new);
        }
        Ok(())
    }
}

fn cell_formula_string(sh: &Sheet, c: CellRef) -> String {
    match sh.cell(c) {
        Some(cell) if cell.formula.is_some() => cell.input_text(),
        Some(cell) if !cell.value.is_empty() => cell.input_text(),
        _ => String::new(),
    }
}

fn offset_range(range: RangeRef, dr: i64, dc: i64) -> Result<RangeRef, VbaError> {
    let start = range.start.offset(dr, dc).ok_or_else(|| runtime_err(1004, "Offset out of sheet bounds"))?;
    let end = range.end.offset(dr, dc).ok_or_else(|| runtime_err(1004, "Offset out of sheet bounds"))?;
    Ok(RangeRef::new(start, end))
}

fn sub_range_row(range: RangeRef, idx_1: i64) -> Result<RangeRef, VbaError> {
    let target = i64::from(range.start.row) + idx_1 - 1;
    if !(0..i64::from(MAX_ROWS)).contains(&target) {
        return Err(runtime_err(1004, format!("Rows({idx_1}) out of sheet bounds")));
    }
    let row = target as u32;
    Ok(RangeRef::new(CellRef::new(row, range.start.col), CellRef::new(row, range.end.col)))
}

fn sub_range_col(range: RangeRef, arg: &Variant) -> Result<RangeRef, VbaError> {
    let offset = match arg {
        Variant::String(s) => match letters_to_col(s.trim()) {
            Some(c) => i64::from(c),
            None => arg.to_i64()? - 1,
        },
        _ => arg.to_i64()? - 1,
    };
    let target = i64::from(range.start.col) + offset;
    if !(0..i64::from(MAX_COLS)).contains(&target) {
        return Err(runtime_err(1004, "Columns index out of sheet bounds"));
    }
    let col = target as u32;
    Ok(RangeRef::new(CellRef::new(range.start.row, col), CellRef::new(range.end.row, col)))
}

fn existing_cells_in_range(sheet: Option<&Sheet>, range: RangeRef) -> Vec<CellRef> {
    let Some(sh) = sheet else { return Vec::new() };
    let Some(used) = sh.used_range().and_then(|u| range.intersection(&u)) else {
        return Vec::new();
    };
    sh.cells.iter_range(used).map(|(c, _)| c).collect()
}

fn copy_target_dims(src: RangeRef, dst: RangeRef) -> (u32, u32) {
    if dst.is_single() {
        (src.height(), src.width())
    } else if src.is_single() || (dst.height().is_multiple_of(src.height()) && dst.width().is_multiple_of(src.width())) {
        (dst.height(), dst.width())
    } else {
        (src.height(), src.width())
    }
}

fn build_copied_cell(src: Option<&Cell>, style: StyleId, row_shift: i64, col_shift: i64) -> Option<Cell> {
    let Some(cell) = src else {
        return (style != StyleId::DEFAULT).then(|| Cell::styled(Value::Empty, style));
    };
    let mut next = cell.clone();
    next.style = style;
    if let Some(f) = &cell.formula
        && (row_shift != 0 || col_shift != 0)
        && let Some(expr) = f.expr()
    {
        let shifted = gridcraft_formula::adjust::shift_relative(expr, row_shift, col_shift);
        next.formula = Some(std::sync::Arc::new(Formula::from_expr(shifted)));
    }
    if next.is_blank() { None } else { Some(next) }
}
