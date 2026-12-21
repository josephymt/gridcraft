//! Core VBA standard library functions and built-in constants.

use chrono::{Datelike, Duration, Months, NaiveDate, NaiveDateTime, Timelike};

use crate::error::VbaError;
use crate::variant::{
    Variant, VbaArray, datetime_to_ole_serial, ole_serial_to_datetime, round_bankers,
};

fn bad_call(msg: &str) -> VbaError {
    VbaError::Runtime { number: 5, message: format!("invalid procedure call or argument: {msg}") }
}

fn type_mismatch(msg: &str) -> VbaError {
    VbaError::Runtime { number: 13, message: format!("type mismatch: {msg}") }
}

fn arity_err(name: &str) -> VbaError {
    VbaError::Runtime { number: 450, message: format!("wrong number of arguments for `{name}`") }
}

/// Looks up a built-in VBA/Excel constant (`vbCrLf`, `xlDown`, `xlCalculationManual`, etc.).
pub fn lookup_constant(name: &str) -> Option<Variant> {
    match name.to_ascii_lowercase().as_str() {
        "vbcrlf" => Some(Variant::String("\r\n".into())),
        "vbcr" => Some(Variant::String("\r".into())),
        "vblf" => Some(Variant::String("\n".into())),
        "vbtab" => Some(Variant::String("\t".into())),
        "vbnullstring" => Some(Variant::String(String::new())),
        "vbnullchar" => Some(Variant::String("\0".into())),
        "vbbinarycompare" => Some(Variant::Int(0)),
        "vbtextcompare" => Some(Variant::Int(1)),
        "vbdatabasecompare" => Some(Variant::Int(2)),
        "vbokonly" => Some(Variant::Int(0)),
        "vbokcancel" => Some(Variant::Int(1)),
        "vbabortretryignore" => Some(Variant::Int(2)),
        "vbyesnocancel" => Some(Variant::Int(3)),
        "vbyesno" => Some(Variant::Int(4)),
        "vbretrycancel" => Some(Variant::Int(5)),
        "vbcritical" => Some(Variant::Int(16)),
        "vbquestion" => Some(Variant::Int(32)),
        "vbexclamation" => Some(Variant::Int(48)),
        "vbinformation" => Some(Variant::Int(64)),
        "vbok" => Some(Variant::Int(1)),
        "vbcancel" => Some(Variant::Int(2)),
        "vbabort" => Some(Variant::Int(3)),
        "vbretry" => Some(Variant::Int(4)),
        "vbignore" => Some(Variant::Int(5)),
        "vbyes" => Some(Variant::Int(6)),
        "vbno" => Some(Variant::Int(7)),
        "xlup" => Some(Variant::Int(-4162)),
        "xldown" => Some(Variant::Int(-4121)),
        "xltoleft" => Some(Variant::Int(-4159)),
        "xltoright" => Some(Variant::Int(-4161)),
        "xlcalculationautomatic" => Some(Variant::Int(-4105)),
        "xlcalculationmanual" => Some(Variant::Int(-4135)),
        "xlcalculationsemiautomatic" => Some(Variant::Int(-4104)),
        _ => None,
    }
}

/// Returns `true` if `name` is a known built-in VBA stdlib function.
pub fn is_stdlib(name: &str) -> bool {
    matches!(
        name.to_ascii_lowercase().as_str(),
        "len"
            | "left"
            | "left$"
            | "right"
            | "right$"
            | "mid"
            | "mid$"
            | "instr"
            | "instrrev"
            | "split"
            | "join"
            | "trim"
            | "trim$"
            | "ltrim"
            | "ltrim$"
            | "rtrim"
            | "rtrim$"
            | "ucase"
            | "ucase$"
            | "lcase"
            | "lcase$"
            | "replace"
            | "cstr"
            | "cint"
            | "clng"
            | "cdbl"
            | "cbool"
            | "cdate"
            | "abs"
            | "round"
            | "int"
            | "fix"
            | "sqr"
            | "sgn"
            | "dateserial"
            | "dateadd"
            | "year"
            | "month"
            | "day"
            | "hour"
            | "minute"
            | "second"
            | "lbound"
            | "ubound"
            | "array"
            | "isempty"
            | "isnull"
            | "isnumeric"
            | "isarray"
            | "iserror"
            | "isobject"
            | "iif"
            | "asc"
            | "chr"
            | "chr$"
            | "space"
            | "space$"
            | "string"
            | "string$"
            | "val"
            | "cverr"
            | "rgb"
    )
}

/// Invokes a built-in VBA stdlib function by name (case-insensitive).
pub fn call_stdlib(name: &str, args: &[Option<Variant>]) -> Result<Option<Variant>, VbaError> {
    let lower = name.to_ascii_lowercase();
    let res = match lower.as_str() {
        "len" => fn_len(args)?,
        "left" | "left$" => fn_left(args)?,
        "right" | "right$" => fn_right(args)?,
        "mid" | "mid$" => fn_mid(args)?,
        "instr" => fn_instr(args)?,
        "instrrev" => fn_instrrev(args)?,
        "split" => fn_split(args)?,
        "join" => fn_join(args)?,
        "trim" | "trim$" => fn_trim(args, true, true)?,
        "ltrim" | "ltrim$" => fn_trim(args, true, false)?,
        "rtrim" | "rtrim$" => fn_trim(args, false, true)?,
        "ucase" | "ucase$" => fn_case(args, true)?,
        "lcase" | "lcase$" => fn_case(args, false)?,
        "replace" => fn_replace(args)?,
        "cstr" | "cint" | "clng" | "cdbl" | "cbool" | "cdate" | "val" | "cverr" => return call_conv(&lower, args).map(Some),
        "abs" | "round" | "int" | "fix" | "sqr" | "sgn" => return call_math(&lower, args).map(Some),
        "dateserial" | "dateadd" | "year" | "month" | "day" | "hour" | "minute" | "second" => return call_date(&lower, args).map(Some),
        "lbound" | "ubound" | "array" | "isempty" | "isnull" | "isnumeric" | "isarray" | "iserror" | "isobject" | "iif" | "asc" | "chr"
        | "chr$" | "space" | "space$" | "string" | "string$" | "rgb" => return call_misc(&lower, args).map(Some),
        _ => return Ok(None),
    };
    Ok(Some(res))
}

fn call_conv(lower: &str, args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    let v = req_arg(lower, args, 0)?;
    if args.len() != 1 {
        return Err(arity_err(lower));
    }
    match lower {
        "cstr" => Ok(Variant::String(v.to_vba_string()?)),
        "cint" | "clng" => Ok(Variant::Int(v.to_i64()?)),
        "cdbl" => Ok(Variant::Double(v.to_f64()?)),
        "cbool" => Ok(Variant::Bool(v.to_bool()?)),
        "cdate" => Ok(Variant::Date(v.to_date_serial()?)),
        "val" => Ok(Variant::Double(parse_val(&v.to_vba_string()?))),
        "cverr" => Ok(Variant::Error(u32::try_from(v.to_i64()?).map_err(|_| bad_call("invalid error code"))?)),
        _ => Err(arity_err(lower)),
    }
}

fn call_math(lower: &str, args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    match lower {
        "abs" => {
            if args.len() != 1 {
                return Err(arity_err("Abs"));
            }
            let v = req_arg("Abs", args, 0)?;
            match v {
                Variant::Null => Ok(Variant::Null),
                Variant::Int(i) => Ok(i.checked_abs().map_or_else(|| Variant::Double((*i as f64).abs()), Variant::Int)),
                other => Ok(Variant::Double(other.to_f64()?.abs())),
            }
        }
        "round" => {
            if args.is_empty() || args.len() > 2 {
                return Err(arity_err("Round"));
            }
            let v = req_arg("Round", args, 0)?;
            if matches!(v, Variant::Null) {
                return Ok(Variant::Null);
            }
            let digits = opt_arg(args, 1).map(Variant::to_i64).transpose()?.unwrap_or(0);
            let digits_i32 = i32::try_from(digits).map_err(|_| bad_call("Round digits out of range"))?;
            Ok(Variant::Double(round_bankers(v.to_f64()?, digits_i32)))
        }
        "int" | "fix" => {
            if args.len() != 1 {
                return Err(arity_err(lower));
            }
            let v = req_arg(lower, args, 0)?;
            if matches!(v, Variant::Null) {
                return Ok(Variant::Null);
            }
            match v {
                Variant::Int(i) => Ok(Variant::Int(*i)),
                other => {
                    let f = other.to_f64()?;
                    let r = if lower == "int" { f.floor() } else { f.trunc() };
                    Ok(Variant::Double(r))
                }
            }
        }
        "sqr" => {
            if args.len() != 1 {
                return Err(arity_err("Sqr"));
            }
            let x = req_arg("Sqr", args, 0)?.to_f64()?;
            if x < 0.0 {
                return Err(bad_call("Sqr argument must be non-negative"));
            }
            Ok(Variant::Double(x.sqrt()))
        }
        "sgn" => {
            if args.len() != 1 {
                return Err(arity_err("Sgn"));
            }
            let v = req_arg("Sgn", args, 0)?;
            if matches!(v, Variant::Null) {
                return Ok(Variant::Null);
            }
            let x = v.to_f64()?;
            let s = if x > 0.0 { 1 } else if x < 0.0 { -1 } else { 0 };
            Ok(Variant::Int(s))
        }
        _ => Err(arity_err(lower)),
    }
}

fn call_date(lower: &str, args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    match lower {
        "dateserial" => fn_date_serial(args),
        "dateadd" => fn_date_add(args),
        "year" | "month" | "day" | "hour" | "minute" | "second" => {
            if args.len() != 1 {
                return Err(arity_err(lower));
            }
            let v = req_arg(lower, args, 0)?;
            if matches!(v, Variant::Null) {
                return Ok(Variant::Null);
            }
            let serial = v.to_date_serial()?;
            let dt = ole_serial_to_datetime(serial).ok_or_else(|| bad_call("date out of range"))?;
            let n = match lower {
                "year" => i64::from(dt.date().year()),
                "month" => i64::from(dt.date().month()),
                "day" => i64::from(dt.date().day()),
                "hour" => i64::from(dt.time().hour()),
                "minute" => i64::from(dt.time().minute()),
                _ => i64::from(dt.time().second()),
            };
            Ok(Variant::Int(n))
        }
        _ => Err(arity_err(lower)),
    }
}

fn call_misc(lower: &str, args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    match lower {
        "lbound" | "ubound" => fn_bound(args, lower == "lbound"),
        "array" => {
            let items: Vec<Variant> = args.iter().map(|a| a.clone().unwrap_or(Variant::Empty)).collect();
            Ok(Variant::Array(VbaArray::new_1d(0, items)?))
        }
        "isempty" => {
            if args.len() != 1 {
                return Err(arity_err("IsEmpty"));
            }
            Ok(Variant::Bool(matches!(req_arg("IsEmpty", args, 0)?, Variant::Empty)))
        }
        "isnull" => {
            if args.len() != 1 {
                return Err(arity_err("IsNull"));
            }
            Ok(Variant::Bool(matches!(req_arg("IsNull", args, 0)?, Variant::Null)))
        }
        "isnumeric" => {
            if args.len() != 1 {
                return Err(arity_err("IsNumeric"));
            }
            let v = req_arg("IsNumeric", args, 0)?;
            Ok(Variant::Bool(match v {
                Variant::Int(_) | Variant::Double(_) | Variant::Empty => true,
                Variant::String(s) => s.trim().parse::<f64>().is_ok(),
                _ => false,
            }))
        }
        "isarray" => {
            if args.len() != 1 {
                return Err(arity_err("IsArray"));
            }
            Ok(Variant::Bool(matches!(req_arg("IsArray", args, 0)?, Variant::Array(_))))
        }
        "iserror" => {
            if args.len() != 1 {
                return Err(arity_err("IsError"));
            }
            Ok(Variant::Bool(matches!(req_arg("IsError", args, 0)?, Variant::Error(_))))
        }
        "isobject" => {
            if args.len() != 1 {
                return Err(arity_err("IsObject"));
            }
            Ok(Variant::Bool(matches!(req_arg("IsObject", args, 0)?, Variant::Object(_))))
        }
        "rgb" => fn_rgb(args),
        "iif" => {
            if args.len() != 3 {
                return Err(arity_err("IIf"));
            }
            let cond = req_arg("IIf", args, 0)?.to_bool()?;
            let picked = if cond { req_arg("IIf", args, 1)? } else { req_arg("IIf", args, 2)? };
            Ok(picked.clone())
        }
        "asc" => {
            if args.len() != 1 {
                return Err(arity_err("Asc"));
            }
            let s = req_arg("Asc", args, 0)?.to_vba_string()?;
            let ch = s.chars().next().ok_or_else(|| bad_call("Asc on empty string"))?;
            Ok(Variant::Int(i64::from(u32::from(ch))))
        }
        "chr" | "chr$" => {
            if args.len() != 1 {
                return Err(arity_err("Chr"));
            }
            let code = u32::try_from(req_arg("Chr", args, 0)?.to_i64()?).map_err(|_| bad_call("invalid char code"))?;
            let ch = char::from_u32(code).ok_or_else(|| bad_call("invalid Unicode codepoint"))?;
            Ok(Variant::String(ch.to_string()))
        }
        "space" | "space$" => {
            if args.len() != 1 {
                return Err(arity_err("Space"));
            }
            let n = usize::try_from(req_arg("Space", args, 0)?.to_i64()?).map_err(|_| bad_call("negative Space count"))?;
            Ok(Variant::String(" ".repeat(n.min(1_000_000))))
        }
        "string" | "string$" => {
            if args.len() != 2 {
                return Err(arity_err("String"));
            }
            let n = usize::try_from(req_arg("String", args, 0)?.to_i64()?).map_err(|_| bad_call("negative String count"))?;
            let ch = match req_arg("String", args, 1)? {
                Variant::String(s) => s.chars().next().ok_or_else(|| bad_call("empty String char"))?,
                other => {
                    let code = u32::try_from(other.to_i64()?).map_err(|_| bad_call("invalid char code"))?;
                    char::from_u32(code).ok_or_else(|| bad_call("invalid char code"))?
                }
            };
            Ok(Variant::String(std::iter::repeat_n(ch, n.min(1_000_000)).collect()))
        }
        _ => Err(arity_err(lower)),
    }
}

/// VBA `RGB(red, green, blue)` returning standard Win32/Excel OLE color (`0x00BBGGRR`).
fn fn_rgb(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() != 3 {
        return Err(arity_err("RGB"));
    }
    let r = req_arg("RGB", args, 0)?.to_i64()?;
    let g = req_arg("RGB", args, 1)?.to_i64()?;
    let b = req_arg("RGB", args, 2)?.to_i64()?;
    if r < 0 || g < 0 || b < 0 {
        return Err(bad_call("RGB color component must be non-negative"));
    }
    let rr = r.min(255);
    let gg = g.min(255);
    let bb = b.min(255);
    Ok(Variant::Int(rr | (gg << 8) | (bb << 16)))
}

fn req_arg<'a>(name: &str, args: &'a [Option<Variant>], idx: usize) -> Result<&'a Variant, VbaError> {
    args.get(idx).and_then(Option::as_ref).ok_or_else(|| arity_err(name))
}

fn opt_arg(args: &[Option<Variant>], idx: usize) -> Option<&Variant> {
    args.get(idx).and_then(Option::as_ref)
}

fn fn_len(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() != 1 {
        return Err(arity_err("Len"));
    }
    let v = req_arg("Len", args, 0)?;
    if matches!(v, Variant::Null) {
        return Ok(Variant::Null);
    }
    let s = v.to_vba_string()?;
    Ok(Variant::Int(s.chars().count() as i64))
}

fn fn_left(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() != 2 {
        return Err(arity_err("Left"));
    }
    let v = req_arg("Left", args, 0)?;
    if matches!(v, Variant::Null) {
        return Ok(Variant::Null);
    }
    let n = req_arg("Left", args, 1)?.to_i64()?;
    if n < 0 {
        return Err(bad_call("Left length < 0"));
    }
    let s = v.to_vba_string()?;
    Ok(Variant::String(s.chars().take(n as usize).collect()))
}

fn fn_right(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() != 2 {
        return Err(arity_err("Right"));
    }
    let v = req_arg("Right", args, 0)?;
    if matches!(v, Variant::Null) {
        return Ok(Variant::Null);
    }
    let n = req_arg("Right", args, 1)?.to_i64()?;
    if n < 0 {
        return Err(bad_call("Right length < 0"));
    }
    let s = v.to_vba_string()?;
    let chars: Vec<char> = s.chars().collect();
    let keep = (n as usize).min(chars.len());
    Ok(Variant::String(chars[chars.len() - keep..].iter().collect()))
}

fn fn_mid(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() < 2 || args.len() > 3 {
        return Err(arity_err("Mid"));
    }
    let v = req_arg("Mid", args, 0)?;
    if matches!(v, Variant::Null) {
        return Ok(Variant::Null);
    }
    let start = req_arg("Mid", args, 1)?.to_i64()?;
    if start < 1 {
        return Err(bad_call("Mid start < 1"));
    }
    let len = opt_arg(args, 2).map(Variant::to_i64).transpose()?;
    if len.is_some_and(|l| l < 0) {
        return Err(bad_call("Mid length < 0"));
    }
    let s = v.to_vba_string()?;
    let skipped = s.chars().skip((start - 1) as usize);
    let out: String = match len {
        Some(l) => skipped.take(l as usize).collect(),
        None => skipped.collect(),
    };
    Ok(Variant::String(out))
}

fn fn_instr(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    let (start, hay, needle, compare) = match args.len() {
        2 => (1i64, req_arg("InStr", args, 0)?, req_arg("InStr", args, 1)?, 0i64),
        3 => (req_arg("InStr", args, 0)?.to_i64()?, req_arg("InStr", args, 1)?, req_arg("InStr", args, 2)?, 0i64),
        4 => (
            req_arg("InStr", args, 0)?.to_i64()?,
            req_arg("InStr", args, 1)?,
            req_arg("InStr", args, 2)?,
            opt_arg(args, 3).map(Variant::to_i64).transpose()?.unwrap_or(0),
        ),
        _ => return Err(arity_err("InStr")),
    };
    if start < 1 {
        return Err(bad_call("InStr start < 1"));
    }
    if matches!(hay, Variant::Null) || matches!(needle, Variant::Null) {
        return Ok(Variant::Null);
    }
    let h = hay.to_vba_string()?;
    let n = needle.to_vba_string()?;
    let h_chars: Vec<char> = h.chars().collect();
    let start_idx = (start - 1) as usize;
    if start_idx > h_chars.len() {
        return Ok(Variant::Int(0));
    }
    if n.is_empty() {
        return Ok(Variant::Int(if h_chars.is_empty() { 0 } else { start }));
    }
    let n_chars: Vec<char> = n.chars().collect();
    let ci = compare == 1;
    let found = h_chars[start_idx..]
        .windows(n_chars.len())
        .position(|w| chars_match(w, &n_chars, ci))
        .map_or(0, |offset| (start_idx + offset + 1) as i64);
    Ok(Variant::Int(found))
}

fn fn_instrrev(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() < 2 || args.len() > 4 {
        return Err(arity_err("InStrRev"));
    }
    let hay = req_arg("InStrRev", args, 0)?;
    let needle = req_arg("InStrRev", args, 1)?;
    if matches!(hay, Variant::Null) || matches!(needle, Variant::Null) {
        return Ok(Variant::Null);
    }
    let h_chars: Vec<char> = hay.to_vba_string()?.chars().collect();
    let n_chars: Vec<char> = needle.to_vba_string()?.chars().collect();
    let start = opt_arg(args, 2).map(Variant::to_i64).transpose()?.unwrap_or(-1);
    let compare = opt_arg(args, 3).map(Variant::to_i64).transpose()?.unwrap_or(0);
    let end_limit = if start == -1 {
        h_chars.len()
    } else if start < 1 {
        return Err(bad_call("InStrRev start < 1"));
    } else {
        (start as usize).min(h_chars.len())
    };
    if n_chars.is_empty() {
        return Ok(Variant::Int(end_limit as i64));
    }
    if n_chars.len() > end_limit {
        return Ok(Variant::Int(0));
    }
    let ci = compare == 1;
    let found = h_chars[..end_limit]
        .windows(n_chars.len())
        .rposition(|w| chars_match(w, &n_chars, ci))
        .map_or(0, |pos| (pos + 1) as i64);
    Ok(Variant::Int(found))
}

fn chars_match(a: &[char], b: &[char], case_insensitive: bool) -> bool {
    if !case_insensitive {
        return a == b;
    }
    a.iter().zip(b).all(|(x, y)| x.to_lowercase().eq(y.to_lowercase()))
}

fn fn_split(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.is_empty() || args.len() > 4 {
        return Err(arity_err("Split"));
    }
    let expr = req_arg("Split", args, 0)?.to_vba_string()?;
    let delim = opt_arg(args, 1).map(Variant::to_vba_string).transpose()?.unwrap_or_else(|| " ".to_string());
    let limit = opt_arg(args, 2).map(Variant::to_i64).transpose()?.unwrap_or(-1);
    let compare = opt_arg(args, 3).map(Variant::to_i64).transpose()?.unwrap_or(0);
    if expr.is_empty() {
        return Ok(Variant::Array(VbaArray::new_1d(0, Vec::new())?));
    }
    if delim.is_empty() || limit == 1 {
        return Ok(Variant::Array(VbaArray::new_1d(0, vec![Variant::String(expr)])?));
    }
    if limit < -1 || limit == 0 {
        return Ok(Variant::Array(VbaArray::new_1d(0, Vec::new())?));
    }
    let parts = split_with_compare(&expr, &delim, limit, compare == 1);
    let variants = parts.into_iter().map(Variant::String).collect();
    Ok(Variant::Array(VbaArray::new_1d(0, variants)?))
}

fn split_with_compare(expr: &str, delim: &str, limit: i64, ci: bool) -> Vec<String> {
    let h: Vec<char> = expr.chars().collect();
    let d: Vec<char> = delim.chars().collect();
    let mut out = Vec::new();
    let mut start = 0usize;
    let mut i = 0usize;
    while i + d.len() <= h.len() {
        if limit > 0 && out.len() + 1 >= (limit as usize) {
            break;
        }
        if chars_match(&h[i..i + d.len()], &d, ci) {
            out.push(h[start..i].iter().collect());
            i += d.len();
            start = i;
        } else {
            i += 1;
        }
    }
    out.push(h[start..].iter().collect());
    out
}

fn fn_join(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.is_empty() || args.len() > 2 {
        return Err(arity_err("Join"));
    }
    let arr = match req_arg("Join", args, 0)? {
        Variant::Array(a) => a,
        _ => return Err(type_mismatch("Join expects an array")),
    };
    let delim = opt_arg(args, 1).map(Variant::to_vba_string).transpose()?.unwrap_or_else(|| " ".to_string());
    let mut parts = Vec::with_capacity(arr.data.len());
    for item in &arr.data {
        parts.push(item.to_vba_string()?);
    }
    Ok(Variant::String(parts.join(&delim)))
}

fn fn_trim(args: &[Option<Variant>], left: bool, right: bool) -> Result<Variant, VbaError> {
    if args.len() != 1 {
        return Err(arity_err("Trim"));
    }
    let v = req_arg("Trim", args, 0)?;
    if matches!(v, Variant::Null) {
        return Ok(Variant::Null);
    }
    let s = v.to_vba_string()?;
    let trimmed = match (left, right) {
        (true, true) => s.trim_matches(' '),
        (true, false) => s.trim_start_matches(' '),
        (false, true) => s.trim_end_matches(' '),
        (false, false) => s.as_str(),
    };
    Ok(Variant::String(trimmed.to_string()))
}

fn fn_case(args: &[Option<Variant>], upper: bool) -> Result<Variant, VbaError> {
    if args.len() != 1 {
        return Err(arity_err(if upper { "UCase" } else { "LCase" }));
    }
    let v = req_arg("Case", args, 0)?;
    if matches!(v, Variant::Null) {
        return Ok(Variant::Null);
    }
    let s = v.to_vba_string()?;
    Ok(Variant::String(if upper { s.to_uppercase() } else { s.to_lowercase() }))
}

fn fn_replace(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() < 3 || args.len() > 6 {
        return Err(arity_err("Replace"));
    }
    let expr = req_arg("Replace", args, 0)?.to_vba_string()?;
    let find = req_arg("Replace", args, 1)?.to_vba_string()?;
    let repl = req_arg("Replace", args, 2)?.to_vba_string()?;
    let start = opt_arg(args, 3).map(Variant::to_i64).transpose()?.unwrap_or(1);
    let count = opt_arg(args, 4).map(Variant::to_i64).transpose()?.unwrap_or(-1);
    let compare = opt_arg(args, 5).map(Variant::to_i64).transpose()?.unwrap_or(0);
    if start < 1 {
        return Err(bad_call("Replace start < 1"));
    }
    let h: Vec<char> = expr.chars().collect();
    let start_idx = (start - 1) as usize;
    if start_idx >= h.len() {
        return Ok(Variant::String(String::new()));
    }
    let tail = &h[start_idx..];
    if find.is_empty() || count == 0 {
        return Ok(Variant::String(tail.iter().collect()));
    }
    let f: Vec<char> = find.chars().collect();
    let mut out = String::new();
    let mut i = 0usize;
    let mut done = 0i64;
    let ci = compare == 1;
    while i < tail.len() {
        if (count < 0 || done < count) && i + f.len() <= tail.len() && chars_match(&tail[i..i + f.len()], &f, ci) {
            out.push_str(&repl);
            i += f.len();
            done += 1;
        } else {
            out.push(tail[i]);
            i += 1;
        }
    }
    Ok(Variant::String(out))
}

fn fn_date_serial(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() != 3 {
        return Err(arity_err("DateSerial"));
    }
    let mut year = i32::try_from(req_arg("DateSerial", args, 0)?.to_i64()?).map_err(|_| bad_call("year out of range"))?;
    let month = req_arg("DateSerial", args, 1)?.to_i64()?;
    let day = req_arg("DateSerial", args, 2)?.to_i64()?;
    if (0..=29).contains(&year) {
        year += 2000;
    } else if (30..=99).contains(&year) {
        year += 1900;
    }
    let jan1 = NaiveDate::from_ymd_opt(year, 1, 1).ok_or_else(|| bad_call("year out of range"))?;
    let month_offset = month - 1;
    let shifted_month = if month_offset >= 0 {
        let m = u32::try_from(month_offset).map_err(|_| bad_call("month overflow"))?;
        jan1.checked_add_months(Months::new(m))
    } else {
        let m = u32::try_from(-month_offset).map_err(|_| bad_call("month overflow"))?;
        jan1.checked_sub_months(Months::new(m))
    }
    .ok_or_else(|| bad_call("DateSerial month out of range"))?;
    let final_date = shifted_month
        .checked_add_signed(Duration::days(day - 1))
        .ok_or_else(|| bad_call("DateSerial day out of range"))?;
    let dt = final_date.and_hms_opt(0, 0, 0).ok_or_else(|| bad_call("invalid date"))?;
    let serial = datetime_to_ole_serial(dt).ok_or_else(|| bad_call("date serial overflow"))?;
    Ok(Variant::Date(serial))
}

fn fn_date_add(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() != 3 {
        return Err(arity_err("DateAdd"));
    }
    let interval = req_arg("DateAdd", args, 0)?.to_vba_string()?;
    let number = req_arg("DateAdd", args, 1)?.to_i64()?;
    let serial = req_arg("DateAdd", args, 2)?.to_date_serial()?;
    let dt = ole_serial_to_datetime(serial).ok_or_else(|| bad_call("invalid date"))?;
    let next = add_date_interval(dt, interval.trim(), number)?;
    let out_serial = datetime_to_ole_serial(next).ok_or_else(|| bad_call("date serial overflow"))?;
    Ok(Variant::Date(out_serial))
}

fn add_date_interval(dt: NaiveDateTime, interval: &str, number: i64) -> Result<NaiveDateTime, VbaError> {
    match interval.to_ascii_lowercase().as_str() {
        "yyyy" => add_months_dt(dt, number.checked_mul(12).ok_or_else(|| bad_call("DateAdd overflow"))?),
        "q" => add_months_dt(dt, number.checked_mul(3).ok_or_else(|| bad_call("DateAdd overflow"))?),
        "m" => add_months_dt(dt, number),
        "y" | "d" | "w" => dt.checked_add_signed(Duration::days(number)).ok_or_else(|| bad_call("DateAdd overflow")),
        "ww" => dt.checked_add_signed(Duration::weeks(number)).ok_or_else(|| bad_call("DateAdd overflow")),
        "h" => dt.checked_add_signed(Duration::hours(number)).ok_or_else(|| bad_call("DateAdd overflow")),
        "n" => dt.checked_add_signed(Duration::minutes(number)).ok_or_else(|| bad_call("DateAdd overflow")),
        "s" => dt.checked_add_signed(Duration::seconds(number)).ok_or_else(|| bad_call("DateAdd overflow")),
        _ => Err(bad_call(&format!("unknown DateAdd interval `{interval}`"))),
    }
}

fn add_months_dt(dt: NaiveDateTime, months: i64) -> Result<NaiveDateTime, VbaError> {
    let d = if months >= 0 {
        let m = u32::try_from(months).map_err(|_| bad_call("DateAdd month overflow"))?;
        dt.date().checked_add_months(Months::new(m))
    } else {
        let m = u32::try_from(-months).map_err(|_| bad_call("DateAdd month overflow"))?;
        dt.date().checked_sub_months(Months::new(m))
    }
    .ok_or_else(|| bad_call("DateAdd date out of range"))?;
    Ok(NaiveDateTime::new(d, dt.time()))
}

fn fn_bound(args: &[Option<Variant>], is_lower: bool) -> Result<Variant, VbaError> {
    if args.is_empty() || args.len() > 2 {
        return Err(arity_err(if is_lower { "LBound" } else { "UBound" }));
    }
    let arr = match req_arg("Bound", args, 0)? {
        Variant::Array(a) => a,
        _ => return Err(type_mismatch("expected array")),
    };
    let dim_i64 = opt_arg(args, 1).map(Variant::to_i64).transpose()?.unwrap_or(1);
    let dim = usize::try_from(dim_i64).map_err(|_| bad_call("dimension out of range"))?;
    let val = if is_lower { arr.lbound(dim)? } else { arr.ubound(dim)? };
    Ok(Variant::Int(val))
}

fn parse_val(s: &str) -> f64 {
    let clean: String = s.chars().filter(|c| !c.is_whitespace()).collect();
    let mut end = 0usize;
    let bytes = clean.as_bytes();
    if bytes.first().is_some_and(|b| matches!(b, b'+' | b'-')) {
        end += 1;
    }
    let mut seen_dot = false;
    while end < bytes.len() {
        let b = bytes[end];
        if b.is_ascii_digit() {
            end += 1;
        } else if b == b'.' && !seen_dot {
            seen_dot = true;
            end += 1;
        } else {
            break;
        }
    }
    clean[..end].parse::<f64>().unwrap_or(0.0)
}

#[cfg(test)]
mod tests {
    use super::call_stdlib;
    use crate::variant::{Variant, parse_vba_date};

    fn call(name: &str, args: Vec<Variant>) -> Result<Variant, Box<dyn std::error::Error>> {
        let wrapped: Vec<Option<Variant>> = args.into_iter().map(Some).collect();
        Ok(call_stdlib(name, &wrapped)?.ok_or("missing stdlib")?)
    }

    #[test]
    fn string_conversion_and_math_functions() -> Result<(), Box<dyn std::error::Error>> {
        assert_eq!(call("Len", vec![Variant::String("hello".into())])?, Variant::Int(5));
        assert_eq!(call("Left", vec![Variant::String("abcdef".into()), Variant::Int(3)])?, Variant::String("abc".into()));
        assert_eq!(call("Right", vec![Variant::String("abcdef".into()), Variant::Int(2)])?, Variant::String("ef".into()));
        assert_eq!(call("Mid", vec![Variant::String("abcdef".into()), Variant::Int(2), Variant::Int(3)])?, Variant::String("bcd".into()));
        assert_eq!(call("InStr", vec![Variant::String("Hello World".into()), Variant::String("world".into())])?, Variant::Int(0));
        assert_eq!(
            call("InStr", vec![Variant::Int(1), Variant::String("Hello World".into()), Variant::String("world".into()), Variant::Int(1)])?,
            Variant::Int(7)
        );
        let split = call("Split", vec![Variant::String("a,b,c".into()), Variant::String(",".into())])?;
        assert_eq!(call("Join", vec![split, Variant::String("-".into())])?, Variant::String("a-b-c".into()));
        assert_eq!(call("Trim", vec![Variant::String("  hi  ".into())])?, Variant::String("hi".into()));
        assert_eq!(call("UCase", vec![Variant::String("Abc".into())])?, Variant::String("ABC".into()));
        assert_eq!(call("LCase", vec![Variant::String("AbC".into())])?, Variant::String("abc".into()));
        assert_eq!(
            call("Replace", vec![Variant::String("foo bar foo".into()), Variant::String("foo".into()), Variant::String("baz".into())])?,
            Variant::String("baz bar baz".into())
        );
        assert_eq!(call("CStr", vec![Variant::Int(42)])?, Variant::String("42".into()));
        assert_eq!(call("CInt", vec![Variant::Double(2.5)])?, Variant::Int(2));
        assert_eq!(call("CDbl", vec![Variant::String("3.5".into())])?, Variant::Double(3.5));
        assert_eq!(call("Abs", vec![Variant::Int(-9)])?, Variant::Int(9));
        assert_eq!(call("Round", vec![Variant::Double(2.345), Variant::Int(2)])?, Variant::Double(2.34));
        assert_eq!(call("Int", vec![Variant::Double(-3.2)])?, Variant::Double(-4.0));
        Ok(())
    }

    #[test]
    fn date_serial_and_date_add_via_chrono() -> Result<(), Box<dyn std::error::Error>> {
        let leap = call("DateSerial", vec![Variant::Int(2024), Variant::Int(3), Variant::Int(0)])?;
        assert_eq!(leap, Variant::Date(parse_vba_date("2024-02-29").ok_or("date")?));

        let next_month = call("DateAdd", vec![Variant::String("m".into()), Variant::Int(1), leap])?;
        assert_eq!(next_month, Variant::Date(parse_vba_date("2024-03-29").ok_or("date")?));

        let clamped = call(
            "DateAdd",
            vec![Variant::String("m".into()), Variant::Int(1), Variant::Date(parse_vba_date("2025-01-31").ok_or("date")?)],
        )?;
        assert_eq!(clamped, Variant::Date(parse_vba_date("2025-02-28").ok_or("date")?));
        Ok(())
    }

    #[test]
    fn excel_constants_and_rgb() -> Result<(), Box<dyn std::error::Error>> {
        use super::lookup_constant;
        assert_eq!(lookup_constant("xlUp"), Some(Variant::Int(-4162)));
        assert_eq!(lookup_constant("xlDown"), Some(Variant::Int(-4121)));
        assert_eq!(lookup_constant("xlToLeft"), Some(Variant::Int(-4159)));
        assert_eq!(lookup_constant("xlToRight"), Some(Variant::Int(-4161)));
        assert_eq!(lookup_constant("xlCalculationAutomatic"), Some(Variant::Int(-4105)));
        assert_eq!(lookup_constant("xlCalculationManual"), Some(Variant::Int(-4135)));
        assert_eq!(lookup_constant("xlCalculationSemiautomatic"), Some(Variant::Int(-4104)));
        assert_eq!(lookup_constant("vbCritical"), Some(Variant::Int(16)));
        assert_eq!(lookup_constant("vbQuestion"), Some(Variant::Int(32)));
        assert_eq!(lookup_constant("vbExclamation"), Some(Variant::Int(48)));
        assert_eq!(lookup_constant("vbInformation"), Some(Variant::Int(64)));
        assert_eq!(lookup_constant("vbYes"), Some(Variant::Int(6)));
        assert_eq!(lookup_constant("vbNo"), Some(Variant::Int(7)));

        assert_eq!(call("RGB", vec![Variant::Int(255), Variant::Int(0), Variant::Int(0)])?, Variant::Int(0x0000FF));
        assert_eq!(call("RGB", vec![Variant::Int(0), Variant::Int(255), Variant::Int(0)])?, Variant::Int(0x00FF00));
        assert_eq!(call("RGB", vec![Variant::Int(0), Variant::Int(0), Variant::Int(255)])?, Variant::Int(0xFF0000));
        assert_eq!(call("RGB", vec![Variant::Int(300), Variant::Int(1), Variant::Int(2)])?, Variant::Int(255 | (1 << 8) | (2 << 16)));
        assert!(call("RGB", vec![Variant::Int(-1), Variant::Int(0), Variant::Int(0)]).is_err());
        Ok(())
    }
}
