//! R1C1 formula conversion and formatting helpers for `Range.FormulaR1C1`.

use gridcraft_core::{CellRef, MAX_COLS, MAX_ROWS, col_to_letters};
use gridcraft_model::Sheet;
use gridcraft_vba::VbaError;

fn runtime_err(number: u32, message: impl Into<String>) -> VbaError {
    VbaError::Runtime { number, message: message.into() }
}

/// Formats a cell's formula in R1C1 notation (`=R[-1]C+RC[-1]`) or its raw value text if it is
/// not a formula cell (matching [`super::range::cell_formula_string`]).
pub(super) fn cell_formula_r1c1_string(sh: &Sheet, c: CellRef) -> String {
    match sh.cell(c) {
        Some(cell) if cell.formula.is_some() => {
            if let Some(expr) = cell.formula.as_ref().and_then(|f| f.expr()) {
                format!("={}", gridcraft_formula::print_r1c1(&expr, c))
            } else {
                cell.input_text()
            }
        }
        Some(cell) if !cell.value.is_empty() => cell.input_text(),
        _ => String::new(),
    }
}

/// Converts an Excel R1C1 formula string (e.g. `=R[-1]C+SUM(R1C1:R3C1)`) to A1 notation relative
/// to `base`.
///
/// Preserves string literals (`"..."`), quoted sheet qualifiers (`'Sheet Name'!`), unquoted sheet
/// qualifiers (`Sheet1!`), structured reference brackets (`[...]`), function calls (`ROUND(...)`),
/// and error literals (`#REF!`).
pub(super) fn r1c1_to_a1(formula: &str, base: CellRef) -> Result<String, VbaError> {
    let bytes = formula.as_bytes();
    let mut out = String::with_capacity(formula.len() + 16);
    let mut i = 0usize;
    let mut prev_ident = false;

    while i < bytes.len() {
        let b = bytes[i];
        if b == b'"' {
            i = copy_quoted(formula, i, b'"', &mut out);
            prev_ident = false;
            continue;
        }
        if b == b'\'' {
            i = copy_quoted(formula, i, b'\'', &mut out);
            prev_ident = false;
            continue;
        }
        if b == b'[' {
            i = copy_bracketed(formula, i, &mut out);
            prev_ident = true;
            continue;
        }
        if !prev_ident
            && matches!(b, b'R' | b'r' | b'C' | b'c')
            && let Some((a1, next_i)) = try_parse_r1c1_ref(formula, i, base)?
        {
            out.push_str(&a1);
            i = next_i;
            prev_ident = true;
            continue;
        }
        let Some(ch) = formula[i..].chars().next() else { break };
        out.push(ch);
        i += ch.len_utf8();
        prev_ident = is_ident_char(ch);
    }

    Ok(out)
}

fn is_ident_char(ch: char) -> bool {
    ch.is_ascii_alphanumeric() || matches!(ch, '_' | '.' | '$')
}

fn is_ident_byte(b: u8) -> bool {
    b.is_ascii_alphanumeric() || matches!(b, b'_' | b'.' | b'$')
}

/// Copies a `'...'` or `"..."` literal (with doubled quote escapes) starting at `start`.
fn copy_quoted(src: &str, start: usize, quote: u8, out: &mut String) -> usize {
    let bytes = src.as_bytes();
    let mut i = start + 1;
    while i < bytes.len() {
        if bytes[i] == quote {
            i += 1;
            if i < bytes.len() && bytes[i] == quote {
                i += 1;
                continue;
            }
            break;
        }
        i += 1;
    }
    out.push_str(&src[start..i]);
    i
}

/// Copies a bracketed segment `[...]` (supporting nested brackets) verbatim.
fn copy_bracketed(src: &str, start: usize, out: &mut String) -> usize {
    let bytes = src.as_bytes();
    let mut depth = 0usize;
    let mut i = start;
    while i < bytes.len() {
        match bytes[i] {
            b'[' => depth += 1,
            b']' => {
                depth = depth.saturating_sub(1);
                i += 1;
                if depth == 0 {
                    break;
                }
                continue;
            }
            _ => {}
        }
        i += 1;
    }
    out.push_str(&src[start..i]);
    i
}

#[derive(Clone, Copy, Debug)]
enum AxisSpec {
    Rel(i64),
    Abs(u32),
}

/// Attempts to parse an R1C1 reference starting at `start`:
/// - Cell ref: `R<row_spec>C<col_spec>`
/// - Whole-row ref: `R<row_spec>:R<row_spec>` or standalone `R<row_spec>`
/// - Whole-column ref: `C<col_spec>:C<col_spec>` or standalone `C<col_spec>`
fn try_parse_r1c1_ref(src: &str, start: usize, base: CellRef) -> Result<Option<(String, usize)>, VbaError> {
    let bytes = src.as_bytes();
    let first = bytes[start].to_ascii_uppercase();
    if first == b'R' {
        let Some((row_spec, after_r)) = parse_axis_spec(src, start + 1) else {
            return Ok(None);
        };
        if after_r < bytes.len() && matches!(bytes[after_r], b'C' | b'c') {
            let Some((col_spec, end)) = parse_axis_spec(src, after_r + 1) else {
                return Ok(None);
            };
            if !is_ref_terminator(bytes, end) {
                return Ok(None);
            }
            let a1 = format_a1_cell(row_spec, col_spec, base)?;
            return Ok(Some((a1, end)));
        }
        return try_parse_row_only(src, row_spec, after_r, base);
    }
    if first == b'C' {
        let Some((col_spec, after_c)) = parse_axis_spec(src, start + 1) else {
            return Ok(None);
        };
        return try_parse_col_only(src, col_spec, after_c, base);
    }
    Ok(None)
}

fn try_parse_row_only(src: &str, first_row: AxisSpec, after_first: usize, base: CellRef) -> Result<Option<(String, usize)>, VbaError> {
    let bytes = src.as_bytes();
    if after_first + 1 < bytes.len()
        && bytes[after_first] == b':'
        && matches!(bytes[after_first + 1], b'R' | b'r')
        && let Some((second_row, end)) = parse_axis_spec(src, after_first + 2)
        && is_ref_terminator(bytes, end)
    {
        let r1 = format_a1_row(first_row, base.row)?;
        let r2 = format_a1_row(second_row, base.row)?;
        return Ok(Some((format!("{r1}:{r2}"), end)));
    }
    if !is_ref_terminator(bytes, after_first) {
        return Ok(None);
    }
    let r1 = format_a1_row(first_row, base.row)?;
    Ok(Some((format!("{r1}:{r1}"), after_first)))
}

fn try_parse_col_only(src: &str, first_col: AxisSpec, after_first: usize, base: CellRef) -> Result<Option<(String, usize)>, VbaError> {
    let bytes = src.as_bytes();
    if after_first + 1 < bytes.len()
        && bytes[after_first] == b':'
        && matches!(bytes[after_first + 1], b'C' | b'c')
        && let Some((second_col, end)) = parse_axis_spec(src, after_first + 2)
        && is_ref_terminator(bytes, end)
    {
        let c1 = format_a1_col(first_col, base.col)?;
        let c2 = format_a1_col(second_col, base.col)?;
        return Ok(Some((format!("{c1}:{c2}"), end)));
    }
    if !is_ref_terminator(bytes, after_first) {
        return Ok(None);
    }
    let c1 = format_a1_col(first_col, base.col)?;
    Ok(Some((format!("{c1}:{c1}"), after_first)))
}

/// Returns true if the byte at `pos` validly terminates an R1C1 reference (not an identifier,
/// function call `(`, or sheet qualifier `!`).
fn is_ref_terminator(bytes: &[u8], pos: usize) -> bool {
    let Some(&b) = bytes.get(pos) else { return true };
    !is_ident_byte(b) && b != b'(' && b != b'!'
}

/// Parses an optional `[offset]` or `<1-based-abs>` axis specifier immediately after `R` or `C`.
fn parse_axis_spec(src: &str, pos: usize) -> Option<(AxisSpec, usize)> {
    let bytes = src.as_bytes();
    if bytes.get(pos) == Some(&b'[') {
        let mut i = pos + 1;
        if matches!(bytes.get(i), Some(b'+' | b'-')) {
            i += 1;
        }
        let digit_start = i;
        while i < bytes.len() && bytes[i].is_ascii_digit() {
            i += 1;
        }
        if i == digit_start || bytes.get(i) != Some(&b']') {
            return None;
        }
        let offset = src[pos + 1..i].parse::<i64>().ok()?;
        return Some((AxisSpec::Rel(offset), i + 1));
    }
    if bytes.get(pos).is_some_and(u8::is_ascii_digit) {
        let mut i = pos;
        while i < bytes.len() && bytes[i].is_ascii_digit() {
            i += 1;
        }
        let n = src[pos..i].parse::<u32>().ok()?;
        if n == 0 {
            return None;
        }
        return Some((AxisSpec::Abs(n - 1), i));
    }
    Some((AxisSpec::Rel(0), pos))
}

fn resolve_axis(spec: AxisSpec, base: u32, max: u32, axis: &str) -> Result<(u32, bool), VbaError> {
    match spec {
        AxisSpec::Abs(idx) => {
            if idx >= max {
                return Err(runtime_err(1004, format!("R1C1 {axis} index out of sheet bounds")));
            }
            Ok((idx, true))
        }
        AxisSpec::Rel(delta) => {
            let target = i64::from(base) + delta;
            if target < 0 || target >= i64::from(max) {
                return Err(runtime_err(1004, format!("R1C1 relative {axis} offset out of sheet bounds")));
            }
            Ok((target as u32, false))
        }
    }
}

fn format_a1_cell(row_spec: AxisSpec, col_spec: AxisSpec, base: CellRef) -> Result<String, VbaError> {
    let (row, row_abs) = resolve_axis(row_spec, base.row, MAX_ROWS, "row")?;
    let (col, col_abs) = resolve_axis(col_spec, base.col, MAX_COLS, "column")?;
    let ca = if col_abs { "$" } else { "" };
    let ra = if row_abs { "$" } else { "" };
    Ok(format!("{ca}{}{ra}{}", col_to_letters(col), row + 1))
}

fn format_a1_row(row_spec: AxisSpec, base_row: u32) -> Result<String, VbaError> {
    let (row, abs) = resolve_axis(row_spec, base_row, MAX_ROWS, "row")?;
    Ok(if abs { format!("${}", row + 1) } else { format!("{}", row + 1) })
}

fn format_a1_col(col_spec: AxisSpec, base_col: u32) -> Result<String, VbaError> {
    let (col, abs) = resolve_axis(col_spec, base_col, MAX_COLS, "column")?;
    Ok(if abs { format!("${}", col_to_letters(col)) } else { col_to_letters(col) })
}

#[cfg(test)]
mod tests {
    use gridcraft_core::CellRef;

    use super::r1c1_to_a1;

    #[test]
    fn converts_relative_absolute_ranges_sheets_and_literals() -> Result<(), Box<dyn std::error::Error>> {
        let c2 = CellRef::new(1, 2); // C2
        assert_eq!(r1c1_to_a1("=R[-1]C+RC[-1]", c2)?, "=C1+B2");
        assert_eq!(r1c1_to_a1("=SUM(R1C1:R3C1)", c2)?, "=SUM($A$1:$A$3)");
        assert_eq!(r1c1_to_a1("=RC", c2)?, "=C2");
        assert_eq!(r1c1_to_a1("=SUM(R1:R3)", c2)?, "=SUM($1:$3)");
        assert_eq!(r1c1_to_a1("=SUM(C[-1]:C[1])", c2)?, "=SUM(B:D)");
        assert_eq!(r1c1_to_a1("=SUM(R)", c2)?, "=SUM(2:2)");
        assert_eq!(r1c1_to_a1("=SUM(C)", c2)?, "=SUM(C:C)");
        assert_eq!(r1c1_to_a1("=ROUND(Sheet1!R[-1]C[1], 2)", c2)?, "=ROUND(Sheet1!D1, 2)");
        assert_eq!(r1c1_to_a1("='My Sheet'!R1C1+R1!R2C2", c2)?, "='My Sheet'!$A$1+R1!$B$2");
        assert_eq!(r1c1_to_a1("=\"R1C1\" & RC[-2]", c2)?, "=\"R1C1\" & A2");
        assert_eq!(r1c1_to_a1("=COS(R1C1)", c2)?, "=COS($A$1)");
        assert!(r1c1_to_a1("=R[-5]C", c2).is_err());
        Ok(())
    }
}

