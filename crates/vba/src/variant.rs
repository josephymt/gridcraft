//! VBA `Variant` value representation, `chrono`-based OLE Automation date conversions, and
//! MS-VBAL coercion, arithmetic, logical, and comparison semantics.

use std::cmp::Ordering;

use chrono::{Duration, NaiveDate, NaiveDateTime, NaiveTime, Timelike};

use crate::error::VbaError;

/// Opaque handle to a host-managed Excel/COM object (`Workbook`, `Worksheet`, `Range`, etc.).
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub struct ObjectHandle(pub u64);

impl ObjectHandle {
    pub const NOTHING: ObjectHandle = ObjectHandle(0);
}

/// Multi-dimensional VBA array with explicit lower/upper bounds per dimension.
#[derive(Clone, Debug, PartialEq)]
pub struct VbaArray {
    pub bounds: Vec<(i64, i64)>,
    pub data: Vec<Variant>,
}

impl VbaArray {
    /// Creates a 1-dimensional array with lower bound `lower` (usually `0` or `1`).
    pub fn new_1d(lower: i64, data: Vec<Variant>) -> Result<Self, VbaError> {
        let upper = if data.is_empty() {
            lower - 1
        } else {
            let len_i64 = i64::try_from(data.len()).map_err(|_| VbaError::Runtime { number: 9, message: "array too large".into() })?;
            lower.checked_add(len_i64 - 1).ok_or_else(|| VbaError::Runtime { number: 9, message: "array bound overflow".into() })?
        };
        Ok(Self { bounds: vec![(lower, upper)], data })
    }

    /// Creates an array with explicit `(lbound, ubound)` bounds filled with `Variant::Empty`.
    pub fn filled(bounds: Vec<(i64, i64)>) -> Result<Self, VbaError> {
        let total = total_len(&bounds)?;
        Ok(Self { bounds, data: vec![Variant::Empty; total] })
    }

    /// Creates an array with explicit `(lbound, ubound)` bounds and row-major `data`.
    pub fn with_bounds(bounds: Vec<(i64, i64)>, data: Vec<Variant>) -> Result<Self, VbaError> {
        let total = total_len(&bounds)?;
        if total != data.len() {
            return Err(VbaError::Runtime {
                number: 9,
                message: format!("array data length {} does not match bounds total {total}", data.len()),
            });
        }
        Ok(Self { bounds, data })
    }

    /// 1-based dimension lower bound (`LBound`).
    pub fn lbound(&self, dim: usize) -> Result<i64, VbaError> {
        self.bounds
            .get(dim.saturating_sub(1))
            .filter(|_| dim >= 1)
            .map(|(lo, _)| *lo)
            .ok_or_else(|| VbaError::Runtime { number: 9, message: "subscript out of range".into() })
    }

    /// 1-based dimension upper bound (`UBound`).
    pub fn ubound(&self, dim: usize) -> Result<i64, VbaError> {
        self.bounds
            .get(dim.saturating_sub(1))
            .filter(|_| dim >= 1)
            .map(|(_, hi)| *hi)
            .ok_or_else(|| VbaError::Runtime { number: 9, message: "subscript out of range".into() })
    }

    pub fn linear_index(&self, indices: &[i64]) -> Result<usize, VbaError> {
        if indices.len() != self.bounds.len() {
            return Err(VbaError::Runtime { number: 9, message: "subscript out of range".into() });
        }
        let mut idx = 0usize;
        for (&i, &(lo, hi)) in indices.iter().zip(&self.bounds) {
            if i < lo || i > hi {
                return Err(VbaError::Runtime { number: 9, message: "subscript out of range".into() });
            }
            let span = usize::try_from(hi - lo + 1).map_err(|_| VbaError::Runtime { number: 9, message: "subscript out of range".into() })?;
            let offset = usize::try_from(i - lo).map_err(|_| VbaError::Runtime { number: 9, message: "subscript out of range".into() })?;
            idx = idx
                .checked_mul(span)
                .and_then(|v| v.checked_add(offset))
                .ok_or_else(|| VbaError::Runtime { number: 9, message: "subscript out of range".into() })?;
        }
        Ok(idx)
    }

    pub fn get(&self, indices: &[i64]) -> Result<&Variant, VbaError> {
        let idx = self.linear_index(indices)?;
        self.data.get(idx).ok_or_else(|| VbaError::Runtime { number: 9, message: "subscript out of range".into() })
    }

    pub fn get_mut(&mut self, indices: &[i64]) -> Result<&mut Variant, VbaError> {
        let idx = self.linear_index(indices)?;
        self.data.get_mut(idx).ok_or_else(|| VbaError::Runtime { number: 9, message: "subscript out of range".into() })
    }
}

fn total_len(bounds: &[(i64, i64)]) -> Result<usize, VbaError> {
    if bounds.is_empty() {
        return Err(VbaError::Runtime { number: 9, message: "array requires at least one dimension".into() });
    }
    let mut total = 1usize;
    for &(lo, hi) in bounds {
        let count = if hi < lo {
            0usize
        } else {
            usize::try_from(hi - lo + 1).map_err(|_| VbaError::Runtime { number: 9, message: "array bound overflow".into() })?
        };
        total = total
            .checked_mul(count)
            .ok_or_else(|| VbaError::Runtime { number: 9, message: "array size overflow".into() })?;
    }
    Ok(total)
}

/// Core VBA `Variant` value.
#[derive(Clone, Debug, Default, PartialEq)]
pub enum Variant {
    #[default]
    Empty,
    Null,
    Bool(bool),
    Int(i64),
    Double(f64),
    String(String),
    /// OLE Automation serial date (`1899-12-30` = `0.0`).
    Date(f64),
    Array(VbaArray),
    Object(ObjectHandle),
    Error(u32),
}

/// Comparison operators in VBA.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum CmpOp {
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
}

fn type_mismatch(msg: &str) -> VbaError {
    VbaError::Runtime { number: 13, message: format!("type mismatch: {msg}") }
}

fn invalid_null() -> VbaError {
    VbaError::Runtime { number: 94, message: "invalid use of Null".into() }
}

fn div_by_zero() -> VbaError {
    VbaError::Runtime { number: 11, message: "division by zero".into() }
}

fn overflow() -> VbaError {
    VbaError::Runtime { number: 6, message: "overflow".into() }
}

/// Banker's rounding (round half to even) matching VBA `CInt` / `CLng` / `Round`.
pub fn round_bankers(v: f64, decimals: i32) -> f64 {
    if !v.is_finite() {
        return v;
    }
    let scale = 10f64.powi(decimals.clamp(-15, 15));
    let scaled = v * scale;
    let floored = scaled.floor();
    let frac = scaled - floored;
    let rounded = if (frac - 0.5).abs() < 1e-12 {
        if (floored as i64) % 2 == 0 { floored } else { floored + 1.0 }
    } else if frac > 0.5 {
        floored + 1.0
    } else {
        floored
    };
    rounded / scale
}

fn ole_epoch() -> Option<NaiveDate> {
    NaiveDate::from_ymd_opt(1899, 12, 30)
}

/// Converts a `chrono::NaiveDateTime` to an OLE Automation `Date` serial (`1899-12-30` = `0.0`).
pub fn datetime_to_ole_serial(dt: NaiveDateTime) -> Option<f64> {
    let epoch = ole_epoch()?;
    let days = dt.date().signed_duration_since(epoch).num_days() as f64;
    let secs = dt.time().num_seconds_from_midnight() as f64 + (dt.time().nanosecond() as f64 / 1_000_000_000.0);
    let frac = secs / 86_400.0;
    if days >= 0.0 { Some(days + frac) } else { Some(days - frac) }
}

/// Converts an OLE Automation `Date` serial to a `chrono::NaiveDateTime`.
pub fn ole_serial_to_datetime(serial: f64) -> Option<NaiveDateTime> {
    if !serial.is_finite() {
        return None;
    }
    let epoch = ole_epoch()?;
    let whole_days = serial.trunc() as i64;
    let day = epoch.checked_add_signed(Duration::days(whole_days))?;
    let frac_secs = (serial.fract().abs() * 86_400.0).round() as i64;
    let time = NaiveTime::from_num_seconds_from_midnight_opt((frac_secs.clamp(0, 86_399)) as u32, 0)?;
    Some(NaiveDateTime::new(day, time))
}

/// Parses a VBA date/time string or `#...#` literal using `chrono`.
pub fn parse_vba_date(raw: &str) -> Option<f64> {
    let s = raw.trim();
    if s.is_empty() {
        return None;
    }
    for fmt in [
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %I:%M:%S %p",
        "%Y-%m-%d %H:%M",
        "%m/%d/%Y %H:%M:%S",
        "%m/%d/%Y %I:%M:%S %p",
        "%m/%d/%Y %H:%M",
        "%Y/%m/%d %H:%M:%S",
        "%d-%b-%Y %H:%M:%S",
    ] {
        if let Ok(dt) = NaiveDateTime::parse_from_str(s, fmt) {
            return datetime_to_ole_serial(dt);
        }
    }
    for fmt in ["%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y", "%Y/%m/%d", "%d-%b-%Y", "%B %d, %Y", "%b %d, %Y"] {
        if let Ok(d) = NaiveDate::parse_from_str(s, fmt) {
            return datetime_to_ole_serial(d.and_hms_opt(0, 0, 0)?);
        }
    }
    for fmt in ["%H:%M:%S", "%I:%M:%S %p", "%H:%M", "%I:%M %p"] {
        if let Ok(t) = NaiveTime::parse_from_str(s, fmt) {
            let epoch = ole_epoch()?;
            return datetime_to_ole_serial(NaiveDateTime::new(epoch, t));
        }
    }
    None
}

/// Formats an OLE Automation `Date` serial to a readable VBA string.
pub fn format_vba_date(serial: f64) -> String {
    let Some(dt) = ole_serial_to_datetime(serial) else {
        return String::from("0");
    };
    if dt.time() == NaiveTime::MIN {
        dt.date().format("%Y-%m-%d").to_string()
    } else if serial.trunc() == 0.0 {
        dt.time().format("%H:%M:%S").to_string()
    } else {
        dt.format("%Y-%m-%d %H:%M:%S").to_string()
    }
}

fn format_vba_float(d: f64) -> String {
    if d == 0.0 {
        return "0".to_string();
    }
    if d.is_finite() && d.fract() == 0.0 && d.abs() < 1e15 {
        return (d as i64).to_string();
    }
    d.to_string()
}

impl Variant {
    pub fn is_numeric_like(&self) -> bool {
        match self {
            Variant::Empty | Variant::Bool(_) | Variant::Int(_) | Variant::Double(_) | Variant::Date(_) => true,
            Variant::String(s) => s.trim().parse::<f64>().is_ok(),
            Variant::Null | Variant::Array(_) | Variant::Object(_) | Variant::Error(_) => false,
        }
    }

    pub fn to_bool(&self) -> Result<bool, VbaError> {
        match self {
            Variant::Empty => Ok(false),
            Variant::Null => Err(invalid_null()),
            Variant::Bool(b) => Ok(*b),
            Variant::Int(i) => Ok(*i != 0),
            Variant::Double(d) | Variant::Date(d) => Ok(*d != 0.0),
            Variant::String(s) => {
                let t = s.trim();
                if t.eq_ignore_ascii_case("true") {
                    Ok(true)
                } else if t.eq_ignore_ascii_case("false") {
                    Ok(false)
                } else if let Ok(n) = t.parse::<f64>() {
                    Ok(n != 0.0)
                } else {
                    Err(type_mismatch("cannot convert string to Boolean"))
                }
            }
            _ => Err(type_mismatch("cannot convert to Boolean")),
        }
    }

    pub fn to_f64(&self) -> Result<f64, VbaError> {
        match self {
            Variant::Empty => Ok(0.0),
            Variant::Null => Err(invalid_null()),
            Variant::Bool(b) => Ok(if *b { -1.0 } else { 0.0 }),
            Variant::Int(i) => Ok(*i as f64),
            Variant::Double(d) | Variant::Date(d) => Ok(*d),
            Variant::String(s) => s.trim().parse::<f64>().map_err(|_| type_mismatch("cannot convert string to Double")),
            _ => Err(type_mismatch("cannot convert to Double")),
        }
    }

    pub fn to_i64(&self) -> Result<i64, VbaError> {
        match self {
            Variant::Empty => Ok(0),
            Variant::Null => Err(invalid_null()),
            Variant::Bool(b) => Ok(if *b { -1 } else { 0 }),
            Variant::Int(i) => Ok(*i),
            Variant::Double(d) | Variant::Date(d) => f64_to_i64_checked(*d),
            Variant::String(s) => {
                let t = s.trim();
                if let Ok(i) = t.parse::<i64>() {
                    Ok(i)
                } else if let Ok(d) = t.parse::<f64>() {
                    f64_to_i64_checked(d)
                } else {
                    Err(type_mismatch("cannot convert string to integer"))
                }
            }
            _ => Err(type_mismatch("cannot convert to integer")),
        }
    }

    pub fn to_date_serial(&self) -> Result<f64, VbaError> {
        match self {
            Variant::Empty => Ok(0.0),
            Variant::Null => Err(invalid_null()),
            Variant::Bool(b) => Ok(if *b { -1.0 } else { 0.0 }),
            Variant::Int(i) => Ok(*i as f64),
            Variant::Double(d) | Variant::Date(d) => Ok(*d),
            Variant::String(s) => parse_vba_date(s).ok_or_else(|| type_mismatch("invalid date string")),
            _ => Err(type_mismatch("cannot convert to Date")),
        }
    }

    pub fn to_vba_string(&self) -> Result<String, VbaError> {
        match self {
            Variant::Empty => Ok(String::new()),
            Variant::Null => Err(invalid_null()),
            Variant::Bool(b) => Ok(if *b { "True" } else { "False" }.to_string()),
            Variant::Int(i) => Ok(i.to_string()),
            Variant::Double(d) => Ok(format_vba_float(*d)),
            Variant::Date(d) => Ok(format_vba_date(*d)),
            Variant::String(s) => Ok(s.clone()),
            Variant::Error(code) => Ok(format!("Error {code}")),
            Variant::Array(_) | Variant::Object(_) => Err(type_mismatch("cannot convert to String")),
        }
    }

    /// `&` concatenation operator (`Empty` and `Null` both coerce to `""`).
    pub fn concat(&self, rhs: &Variant) -> Result<Variant, VbaError> {
        let a = match self {
            Variant::Null => String::new(),
            other => other.to_vba_string()?,
        };
        let b = match rhs {
            Variant::Null => String::new(),
            other => other.to_vba_string()?,
        };
        Ok(Variant::String(format!("{a}{b}")))
    }

    /// `+` operator following VBA Variant semantics (`String + String` concatenates, `Null`
    /// propagates, `String + number` attempts numeric coercion).
    pub fn add(&self, rhs: &Variant) -> Result<Variant, VbaError> {
        if matches!(self, Variant::Null) || matches!(rhs, Variant::Null) {
            return Ok(Variant::Null);
        }
        match (self, rhs) {
            (Variant::String(a), Variant::String(b)) => Ok(Variant::String(format!("{a}{b}"))),
            (Variant::String(a), Variant::Empty) => Ok(Variant::String(a.clone())),
            (Variant::Empty, Variant::String(b)) => Ok(Variant::String(b.clone())),
            (Variant::Date(a), other) => Ok(Variant::Date(*a + other.to_f64()?)),
            (other, Variant::Date(b)) => Ok(Variant::Date(other.to_f64()? + *b)),
            _ => add_numeric(self, rhs),
        }
    }

    pub fn sub(&self, rhs: &Variant) -> Result<Variant, VbaError> {
        if matches!(self, Variant::Null) || matches!(rhs, Variant::Null) {
            return Ok(Variant::Null);
        }
        match (self, rhs) {
            (Variant::Date(a), Variant::Date(b)) => Ok(Variant::Double(*a - *b)),
            (Variant::Date(a), other) => Ok(Variant::Date(*a - other.to_f64()?)),
            (other, Variant::Date(b)) => Ok(Variant::Date(other.to_f64()? - *b)),
            _ => sub_numeric(self, rhs),
        }
    }

    pub fn mul(&self, rhs: &Variant) -> Result<Variant, VbaError> {
        if matches!(self, Variant::Null) || matches!(rhs, Variant::Null) {
            return Ok(Variant::Null);
        }
        if is_int_like(self) && is_int_like(rhs) {
            let (a, b) = (self.to_i64()?, rhs.to_i64()?);
            return Ok(match a.checked_mul(b) {
                Some(v) => Variant::Int(v),
                None => Variant::Double((a as f64) * (b as f64)),
            });
        }
        Ok(Variant::Double(self.to_f64()? * rhs.to_f64()?))
    }

    pub fn div(&self, rhs: &Variant) -> Result<Variant, VbaError> {
        if matches!(self, Variant::Null) || matches!(rhs, Variant::Null) {
            return Ok(Variant::Null);
        }
        let (a, b) = (self.to_f64()?, rhs.to_f64()?);
        if b == 0.0 {
            return Err(div_by_zero());
        }
        Ok(Variant::Double(a / b))
    }

    pub fn int_div(&self, rhs: &Variant) -> Result<Variant, VbaError> {
        if matches!(self, Variant::Null) || matches!(rhs, Variant::Null) {
            return Ok(Variant::Null);
        }
        let (a, b) = (self.to_i64()?, rhs.to_i64()?);
        if b == 0 {
            return Err(div_by_zero());
        }
        a.checked_div(b).map(Variant::Int).ok_or_else(overflow)
    }

    pub fn modulo(&self, rhs: &Variant) -> Result<Variant, VbaError> {
        if matches!(self, Variant::Null) || matches!(rhs, Variant::Null) {
            return Ok(Variant::Null);
        }
        let (a, b) = (self.to_i64()?, rhs.to_i64()?);
        if b == 0 {
            return Err(div_by_zero());
        }
        a.checked_rem(b).map(Variant::Int).ok_or_else(overflow)
    }

    pub fn pow(&self, rhs: &Variant) -> Result<Variant, VbaError> {
        if matches!(self, Variant::Null) || matches!(rhs, Variant::Null) {
            return Ok(Variant::Null);
        }
        Ok(Variant::Double(self.to_f64()?.powf(rhs.to_f64()?)))
    }

    pub fn negate(&self) -> Result<Variant, VbaError> {
        match self {
            Variant::Null => Ok(Variant::Null),
            Variant::Empty => Ok(Variant::Int(0)),
            Variant::Int(i) => Ok(match i.checked_neg() {
                Some(n) => Variant::Int(n),
                None => Variant::Double(-(*i as f64)),
            }),
            Variant::Bool(b) => Ok(Variant::Int(if *b { 1 } else { 0 })),
            Variant::Double(_) | Variant::String(_) | Variant::Date(_) => Ok(Variant::Double(-self.to_f64()?)),
            _ => Err(type_mismatch("cannot negate value")),
        }
    }

    pub fn bit_not(&self) -> Result<Variant, VbaError> {
        match self {
            Variant::Null => Ok(Variant::Null),
            Variant::Bool(b) => Ok(Variant::Bool(!*b)),
            other => Ok(Variant::Int(!other.to_i64()?)),
        }
    }

    pub fn bit_and(&self, rhs: &Variant) -> Result<Variant, VbaError> {
        match (self, rhs) {
            (Variant::Null, Variant::Bool(false)) | (Variant::Bool(false), Variant::Null) => Ok(Variant::Bool(false)),
            (Variant::Null, _) | (_, Variant::Null) => Ok(Variant::Null),
            (Variant::Bool(a), Variant::Bool(b)) => Ok(Variant::Bool(*a && *b)),
            _ => Ok(Variant::Int(self.to_i64()? & rhs.to_i64()?)),
        }
    }

    pub fn bit_or(&self, rhs: &Variant) -> Result<Variant, VbaError> {
        match (self, rhs) {
            (Variant::Null, Variant::Bool(true)) | (Variant::Bool(true), Variant::Null) => Ok(Variant::Bool(true)),
            (Variant::Null, _) | (_, Variant::Null) => Ok(Variant::Null),
            (Variant::Bool(a), Variant::Bool(b)) => Ok(Variant::Bool(*a || *b)),
            _ => Ok(Variant::Int(self.to_i64()? | rhs.to_i64()?)),
        }
    }

    pub fn bit_xor(&self, rhs: &Variant) -> Result<Variant, VbaError> {
        if matches!(self, Variant::Null) || matches!(rhs, Variant::Null) {
            return Ok(Variant::Null);
        }
        match (self, rhs) {
            (Variant::Bool(a), Variant::Bool(b)) => Ok(Variant::Bool(*a ^ *b)),
            _ => Ok(Variant::Int(self.to_i64()? ^ rhs.to_i64()?)),
        }
    }

    pub fn bit_eqv(&self, rhs: &Variant) -> Result<Variant, VbaError> {
        if matches!(self, Variant::Null) || matches!(rhs, Variant::Null) {
            return Ok(Variant::Null);
        }
        match (self, rhs) {
            (Variant::Bool(a), Variant::Bool(b)) => Ok(Variant::Bool(*a == *b)),
            _ => Ok(Variant::Int(!(self.to_i64()? ^ rhs.to_i64()?))),
        }
    }

    pub fn bit_imp(&self, rhs: &Variant) -> Result<Variant, VbaError> {
        match (self, rhs) {
            (Variant::Bool(false), Variant::Null) | (Variant::Null, Variant::Bool(true)) => Ok(Variant::Bool(true)),
            (Variant::Null, _) | (_, Variant::Null) => Ok(Variant::Null),
            (Variant::Bool(a), Variant::Bool(b)) => Ok(Variant::Bool(!*a || *b)),
            _ => Ok(Variant::Int((!self.to_i64()?) | rhs.to_i64()?)),
        }
    }

    /// Evaluates a VBA comparison operator (`=`, `<>`, `<`, `<=`, `>`, `>=`).
    /// String comparisons are case-insensitive; `Null` propagates `Variant::Null`.
    pub fn compare_op(&self, op: CmpOp, rhs: &Variant) -> Result<Variant, VbaError> {
        if matches!(self, Variant::Null) || matches!(rhs, Variant::Null) {
            return Ok(Variant::Null);
        }
        let ord = compare_variants(self, rhs)?;
        let res = match op {
            CmpOp::Eq => ord == Ordering::Equal,
            CmpOp::Ne => ord != Ordering::Equal,
            CmpOp::Lt => ord == Ordering::Less,
            CmpOp::Le => ord != Ordering::Greater,
            CmpOp::Gt => ord == Ordering::Greater,
            CmpOp::Ge => ord != Ordering::Less,
        };
        Ok(Variant::Bool(res))
    }
}

fn f64_to_i64_checked(d: f64) -> Result<i64, VbaError> {
    if !d.is_finite() {
        return Err(overflow());
    }
    let rounded = round_bankers(d, 0);
    if rounded < (i64::MIN as f64) || rounded >= 9_223_372_036_854_775_808.0 {
        return Err(overflow());
    }
    Ok(rounded as i64)
}

fn is_int_like(v: &Variant) -> bool {
    matches!(v, Variant::Empty | Variant::Bool(_) | Variant::Int(_))
}

fn add_numeric(lhs: &Variant, rhs: &Variant) -> Result<Variant, VbaError> {
    if is_int_like(lhs) && is_int_like(rhs) {
        let (a, b) = (lhs.to_i64()?, rhs.to_i64()?);
        return Ok(match a.checked_add(b) {
            Some(v) => Variant::Int(v),
            None => Variant::Double((a as f64) + (b as f64)),
        });
    }
    Ok(Variant::Double(lhs.to_f64()? + rhs.to_f64()?))
}

fn sub_numeric(lhs: &Variant, rhs: &Variant) -> Result<Variant, VbaError> {
    if is_int_like(lhs) && is_int_like(rhs) {
        let (a, b) = (lhs.to_i64()?, rhs.to_i64()?);
        return Ok(match a.checked_sub(b) {
            Some(v) => Variant::Int(v),
            None => Variant::Double((a as f64) - (b as f64)),
        });
    }
    Ok(Variant::Double(lhs.to_f64()? - rhs.to_f64()?))
}

fn numeric_value(v: &Variant) -> Option<f64> {
    match v {
        Variant::Empty => Some(0.0),
        Variant::Bool(b) => Some(if *b { -1.0 } else { 0.0 }),
        Variant::Int(i) => Some(*i as f64),
        Variant::Double(d) | Variant::Date(d) => Some(*d),
        _ => None,
    }
}

fn compare_variants(lhs: &Variant, rhs: &Variant) -> Result<Ordering, VbaError> {
    match (lhs, rhs) {
        (Variant::Empty, Variant::Empty) => Ok(Ordering::Equal),
        (Variant::Empty, Variant::String(s)) => Ok(compare_str_ci("", s)),
        (Variant::String(s), Variant::Empty) => Ok(compare_str_ci(s, "")),
        (Variant::String(a), Variant::String(b)) => Ok(compare_str_ci(a, b)),
        // In VBA Variant comparisons, any numeric/Bool/Date value compares less than any String.
        (Variant::String(_), other) if numeric_value(other).is_some() => Ok(Ordering::Greater),
        (other, Variant::String(_)) if numeric_value(other).is_some() => Ok(Ordering::Less),
        (Variant::Int(a), Variant::Int(b)) => Ok(a.cmp(b)),
        _ => {
            if let (Some(a), Some(b)) = (numeric_value(lhs), numeric_value(rhs)) {
                a.partial_cmp(&b).ok_or_else(|| type_mismatch("cannot compare NaN"))
            } else {
                Err(type_mismatch("cannot compare operands"))
            }
        }
    }
}

fn compare_str_ci(a: &str, b: &str) -> Ordering {
    if a.is_ascii() && b.is_ascii() {
        a.bytes().map(|x| x.to_ascii_lowercase()).cmp(b.bytes().map(|x| x.to_ascii_lowercase()))
    } else {
        a.to_lowercase().cmp(&b.to_lowercase())
    }
}

#[cfg(test)]
mod tests {
    use super::{CmpOp, Variant, VbaArray, format_vba_date, parse_vba_date};

    #[test]
    fn plus_versus_ampersand_and_null_rules() -> Result<(), Box<dyn std::error::Error>> {
        let s1 = Variant::String("10".into());
        let s2 = Variant::String("20".into());
        let n5 = Variant::Int(5);

        assert_eq!(s1.add(&s2)?, Variant::String("1020".into()));
        assert_eq!(s1.add(&n5)?, Variant::Double(15.0));
        assert_eq!(s1.concat(&n5)?, Variant::String("105".into()));
        assert_eq!(Variant::Null.add(&n5)?, Variant::Null);
        assert_eq!(Variant::Null.concat(&n5)?, Variant::String("5".into()));
        assert_eq!(Variant::Empty.concat(&s1)?, Variant::String("10".into()));
        assert!(Variant::String("abc".into()).add(&n5).is_err());
        Ok(())
    }

    #[test]
    fn case_insensitive_comparisons_and_variant_ordering() -> Result<(), Box<dyn std::error::Error>> {
        let a = Variant::String("Hello".into());
        let b = Variant::String("HELLO".into());
        assert_eq!(a.compare_op(CmpOp::Eq, &b)?, Variant::Bool(true));
        assert_eq!(Variant::Empty.compare_op(CmpOp::Eq, &Variant::Int(0))?, Variant::Bool(true));
        assert_eq!(Variant::Empty.compare_op(CmpOp::Eq, &Variant::String(String::new()))?, Variant::Bool(true));
        assert_eq!(Variant::Int(10).compare_op(CmpOp::Lt, &Variant::String("2".into()))?, Variant::Bool(true));
        assert_eq!(Variant::Bool(true).compare_op(CmpOp::Eq, &Variant::Int(-1))?, Variant::Bool(true));
        assert_eq!(Variant::Null.compare_op(CmpOp::Eq, &Variant::Null)?, Variant::Null);
        Ok(())
    }

    #[test]
    fn dates_and_arrays_roundtrip() -> Result<(), Box<dyn std::error::Error>> {
        let serial = parse_vba_date("2026-12-18").ok_or("date should parse")?;
        assert_eq!(format_vba_date(serial), "2026-12-18");

        let mut arr = VbaArray::filled(vec![(1, 2), (1, 3)])?;
        *arr.get_mut(&[2, 3])? = Variant::Int(42);
        assert_eq!(arr.get(&[2, 3])?, &Variant::Int(42));
        assert!(arr.get(&[0, 1]).is_err());
        Ok(())
    }
}
