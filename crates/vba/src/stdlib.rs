//! Core VBA standard library functions and built-in constants.

use chrono::{Datelike, Duration, Months, NaiveDate, NaiveDateTime, NaiveTime, Timelike};

use crate::error::VbaError;
use crate::variant::{
    ObjectHandle, Variant, VbaArray, datetime_to_ole_serial, format_vba_date, ole_serial_to_datetime, parse_vba_date, round_bankers,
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
        "vbcrlf" | "vbnewline" => Some(Variant::String("\r\n".into())),
        "vbcr" => Some(Variant::String("\r".into())),
        "vblf" => Some(Variant::String("\n".into())),
        "vbtab" => Some(Variant::String("\t".into())),
        "vbnullstring" => Some(Variant::String(String::new())),
        "vbnullchar" => Some(Variant::String("\0".into())),
        "vbbinarycompare" => Some(Variant::Int(0)),
        "vbtextcompare" => Some(Variant::Int(1)),
        "vbdatabasecompare" => Some(Variant::Int(2)),
        "vbuppercase" => Some(Variant::Int(1)),
        "vblowercase" => Some(Variant::Int(2)),
        "vbpropercase" => Some(Variant::Int(3)),
        "vbusesystemdayofweek" => Some(Variant::Int(0)),
        "vbsunday" => Some(Variant::Int(1)),
        "vbmonday" => Some(Variant::Int(2)),
        "vbtuesday" => Some(Variant::Int(3)),
        "vbwednesday" => Some(Variant::Int(4)),
        "vbthursday" => Some(Variant::Int(5)),
        "vbfriday" => Some(Variant::Int(6)),
        "vbsaturday" => Some(Variant::Int(7)),
        "vbempty" => Some(Variant::Int(0)),
        "vbnull" => Some(Variant::Int(1)),
        "vbinteger" => Some(Variant::Int(2)),
        "vblong" => Some(Variant::Int(3)),
        "vbsingle" => Some(Variant::Int(4)),
        "vbdouble" => Some(Variant::Int(5)),
        "vbcurrency" => Some(Variant::Int(6)),
        "vbdate" => Some(Variant::Int(7)),
        "vbstring" => Some(Variant::Int(8)),
        "vbobject" => Some(Variant::Int(9)),
        "vberror" => Some(Variant::Int(10)),
        "vbboolean" => Some(Variant::Int(11)),
        "vbvariant" => Some(Variant::Int(12)),
        "vbarray" => Some(Variant::Int(8192)),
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
        "xlascending" => Some(Variant::Int(1)),
        "xldescending" => Some(Variant::Int(2)),
        "xlyes" => Some(Variant::Int(1)),
        "xlno" => Some(Variant::Int(2)),
        "xlguess" => Some(Variant::Int(0)),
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
            | "format"
            | "format$"
            | "strconv"
            | "strcomp"
            | "strreverse"
            | "filter"
            | "cstr"
            | "cint"
            | "clng"
            | "cdbl"
            | "cbool"
            | "cdate"
            | "hex"
            | "hex$"
            | "oct"
            | "oct$"
            | "abs"
            | "round"
            | "int"
            | "fix"
            | "sqr"
            | "sgn"
            | "log"
            | "exp"
            | "sin"
            | "cos"
            | "tan"
            | "atn"
            | "rnd"
            | "now"
            | "date"
            | "time"
            | "dateserial"
            | "dateadd"
            | "datediff"
            | "datevalue"
            | "timeserial"
            | "weekday"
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
            | "isdate"
            | "ismissing"
            | "isarray"
            | "iserror"
            | "isobject"
            | "vartype"
            | "typename"
            | "iif"
            | "choose"
            | "switch"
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
    if let Some(res) = call_string_fn(&lower, args)? {
        return Ok(Some(res));
    }
    if let Some(res) = call_conv(&lower, args)? {
        return Ok(Some(res));
    }
    if let Some(res) = call_math(&lower, args)? {
        return Ok(Some(res));
    }
    if let Some(res) = call_date(&lower, args)? {
        return Ok(Some(res));
    }
    call_misc(&lower, args)
}

fn call_string_fn(lower: &str, args: &[Option<Variant>]) -> Result<Option<Variant>, VbaError> {
    let res = match lower {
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
        "format" | "format$" => fn_format(args)?,
        "strconv" => fn_str_conv(args)?,
        "strcomp" => fn_str_comp(args)?,
        "strreverse" => fn_str_reverse(args)?,
        "filter" => fn_filter(args)?,
        _ => return Ok(None),
    };
    Ok(Some(res))
}

fn call_conv(lower: &str, args: &[Option<Variant>]) -> Result<Option<Variant>, VbaError> {
    if !matches!(lower, "cstr" | "cint" | "clng" | "cdbl" | "cbool" | "cdate" | "val" | "cverr" | "hex" | "hex$" | "oct" | "oct$") {
        return Ok(None);
    }
    if args.len() != 1 {
        return Err(arity_err(lower));
    }
    let v = req_arg(lower, args, 0)?;
    let res = match lower {
        "cstr" => Variant::String(v.to_vba_string()?),
        "cint" | "clng" => Variant::Int(v.to_i64()?),
        "cdbl" => Variant::Double(v.to_f64()?),
        "cbool" => Variant::Bool(v.to_bool()?),
        "cdate" => Variant::Date(v.to_date_serial()?),
        "val" => Variant::Double(parse_val(&v.to_vba_string()?)),
        "cverr" => Variant::Error(u32::try_from(v.to_i64()?).map_err(|_| bad_call("invalid error code"))?),
        "hex" | "hex$" => fn_radix_str(v, 16)?,
        "oct" | "oct$" => fn_radix_str(v, 8)?,
        _ => return Ok(None),
    };
    Ok(Some(res))
}

fn fn_radix_str(v: &Variant, radix: u32) -> Result<Variant, VbaError> {
    if matches!(v, Variant::Null) {
        return Ok(Variant::Null);
    }
    let n = v.to_i64()?;
    let formatted = if n >= 0 {
        if radix == 16 { format!("{n:X}") } else { format!("{n:o}") }
    } else if let Ok(n32) = i32::try_from(n) {
        let u = n32 as u32;
        if radix == 16 { format!("{u:X}") } else { format!("{u:o}") }
    } else {
        let u = n as u64;
        if radix == 16 { format!("{u:X}") } else { format!("{u:o}") }
    };
    Ok(Variant::String(formatted))
}

fn call_math(lower: &str, args: &[Option<Variant>]) -> Result<Option<Variant>, VbaError> {
    let res = match lower {
        "abs" => fn_abs(args)?,
        "round" => fn_round(args)?,
        "int" | "fix" => fn_int_fix(lower, args)?,
        "sqr" => {
            let x = req_single_f64("Sqr", args)?;
            if x < 0.0 {
                return Err(bad_call("Sqr argument must be non-negative"));
            }
            Variant::Double(x.sqrt())
        }
        "sgn" => fn_sgn(args)?,
        "log" => {
            let x = req_single_f64("Log", args)?;
            if x <= 0.0 {
                return Err(bad_call("Log argument must be positive"));
            }
            Variant::Double(x.ln())
        }
        "exp" => {
            let x = req_single_f64("Exp", args)?;
            let r = x.exp();
            if !r.is_finite() {
                return Err(VbaError::Runtime { number: 6, message: "Exp overflow".into() });
            }
            Variant::Double(r)
        }
        "sin" => Variant::Double(req_single_f64("Sin", args)?.sin()),
        "cos" => Variant::Double(req_single_f64("Cos", args)?.cos()),
        "tan" => Variant::Double(req_single_f64("Tan", args)?.tan()),
        "atn" => Variant::Double(req_single_f64("Atn", args)?.atan()),
        "rnd" => fn_rnd_stateless(args)?,
        _ => return Ok(None),
    };
    Ok(Some(res))
}

fn req_single_f64(name: &str, args: &[Option<Variant>]) -> Result<f64, VbaError> {
    if args.len() != 1 {
        return Err(arity_err(name));
    }
    req_arg(name, args, 0)?.to_f64()
}

fn fn_abs(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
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

fn fn_round(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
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

fn fn_int_fix(lower: &str, args: &[Option<Variant>]) -> Result<Variant, VbaError> {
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
            Ok(Variant::Double(if lower == "int" { f.floor() } else { f.trunc() }))
        }
    }
}

fn fn_sgn(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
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

fn fn_rnd_stateless(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() > 1 {
        return Err(arity_err("Rnd"));
    }
    let seed: u32 = match opt_arg(args, 0) {
        Some(v) => (v.to_f64()?.to_bits() as u32) & 0x00FF_FFFF,
        None => 0x0005_0000,
    };
    let next = seed.wrapping_mul(1_140_671_485).wrapping_add(12_820_163) & 0x00FF_FFFF;
    Ok(Variant::Double(f64::from(next) / 16_777_216.0))
}

fn call_date(lower: &str, args: &[Option<Variant>]) -> Result<Option<Variant>, VbaError> {
    let res = match lower {
        "now" => fn_now(args)?,
        "date" => fn_date_today(args)?,
        "time" => fn_time_now(args)?,
        "dateserial" => fn_date_serial(args)?,
        "dateadd" => fn_date_add(args)?,
        "datediff" => fn_date_diff(args)?,
        "datevalue" => fn_date_value(args)?,
        "timeserial" => fn_time_serial(args)?,
        "weekday" => fn_weekday(args)?,
        "year" | "month" | "day" | "hour" | "minute" | "second" => fn_date_part(lower, args)?,
        _ => return Ok(None),
    };
    Ok(Some(res))
}

fn fn_date_part(lower: &str, args: &[Option<Variant>]) -> Result<Variant, VbaError> {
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

fn call_misc(lower: &str, args: &[Option<Variant>]) -> Result<Option<Variant>, VbaError> {
    let res = match lower {
        "lbound" | "ubound" => fn_bound(args, lower == "lbound")?,
        "array" => {
            let items: Vec<Variant> = args.iter().map(|a| a.clone().unwrap_or(Variant::Empty)).collect();
            Variant::Array(VbaArray::new_1d(0, items)?)
        }
        "isempty" | "isnull" | "isnumeric" | "isdate" | "ismissing" | "isarray" | "iserror" | "isobject" => {
            fn_is_predicate(lower, args)?
        }
        "vartype" => fn_var_type(args)?,
        "typename" => fn_type_name(args)?,
        "rgb" => fn_rgb(args)?,
        "iif" => fn_iif(args)?,
        "choose" => fn_choose(args)?,
        "switch" => fn_switch(args)?,
        "asc" => fn_asc(args)?,
        "chr" | "chr$" => fn_chr(args)?,
        "space" | "space$" => fn_space(args)?,
        "string" | "string$" => fn_string_repeat(args)?,
        _ => return Ok(None),
    };
    Ok(Some(res))
}

fn fn_is_predicate(lower: &str, args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() != 1 {
        return Err(arity_err(lower));
    }
    let v = req_arg(lower, args, 0)?;
    let flag = match lower {
        "isempty" => matches!(v, Variant::Empty),
        "isnull" => matches!(v, Variant::Null),
        "isnumeric" => match v {
            Variant::Int(_) | Variant::Double(_) | Variant::Empty => true,
            Variant::String(s) => s.trim().parse::<f64>().is_ok(),
            _ => false,
        },
        "isdate" => match v {
            Variant::Date(_) => true,
            Variant::String(s) => parse_vba_date(s).is_some(),
            _ => false,
        },
        "ismissing" => false,
        "isarray" => matches!(v, Variant::Array(_)),
        "iserror" => matches!(v, Variant::Error(_)),
        "isobject" => matches!(v, Variant::Object(_)),
        _ => false,
    };
    Ok(Variant::Bool(flag))
}

fn fn_var_type(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() != 1 {
        return Err(arity_err("VarType"));
    }
    let code = match req_arg("VarType", args, 0)? {
        Variant::Empty => 0,
        Variant::Null => 1,
        Variant::Int(_) => 3,
        Variant::Double(_) => 5,
        Variant::Date(_) => 7,
        Variant::String(_) => 8,
        Variant::Object(_) => 9,
        Variant::Error(_) => 10,
        Variant::Bool(_) => 11,
        Variant::Array(_) => 8204,
    };
    Ok(Variant::Int(code))
}

fn fn_type_name(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() != 1 {
        return Err(arity_err("TypeName"));
    }
    let name = match req_arg("TypeName", args, 0)? {
        Variant::Empty => "Empty",
        Variant::Null => "Null",
        Variant::Int(_) => "Long",
        Variant::Double(_) => "Double",
        Variant::Date(_) => "Date",
        Variant::String(_) => "String",
        Variant::Object(h) if *h == ObjectHandle::NOTHING => "Nothing",
        Variant::Object(_) => "Object",
        Variant::Error(_) => "Error",
        Variant::Bool(_) => "Boolean",
        Variant::Array(_) => "Variant()",
    };
    Ok(Variant::String(name.to_string()))
}

fn fn_iif(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() != 3 {
        return Err(arity_err("IIf"));
    }
    let cond = req_arg("IIf", args, 0)?.to_bool()?;
    let picked = if cond { req_arg("IIf", args, 1)? } else { req_arg("IIf", args, 2)? };
    Ok(picked.clone())
}

fn fn_choose(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() < 2 {
        return Err(arity_err("Choose"));
    }
    let first = req_arg("Choose", args, 0)?;
    if matches!(first, Variant::Null) {
        return Ok(Variant::Null);
    }
    let idx = first.to_i64()?;
    if idx < 1 {
        return Ok(Variant::Null);
    }
    match usize::try_from(idx).ok().and_then(|i| args.get(i)) {
        Some(Some(v)) => Ok(v.clone()),
        Some(None) => Ok(Variant::Empty),
        None => Ok(Variant::Null),
    }
}

fn fn_switch(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() < 2 || !args.len().is_multiple_of(2) {
        return Err(arity_err("Switch"));
    }
    let (pairs, _) = args.as_chunks::<2>();
    for pair in pairs {
        if let Some(cond_v) = &pair[0]
            && !matches!(cond_v, Variant::Null)
            && cond_v.to_bool()?
        {
            return Ok(pair[1].clone().unwrap_or(Variant::Empty));
        }
    }
    Ok(Variant::Null)
}

fn fn_asc(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() != 1 {
        return Err(arity_err("Asc"));
    }
    let s = req_arg("Asc", args, 0)?.to_vba_string()?;
    let ch = s.chars().next().ok_or_else(|| bad_call("Asc on empty string"))?;
    Ok(Variant::Int(i64::from(u32::from(ch))))
}

fn fn_chr(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() != 1 {
        return Err(arity_err("Chr"));
    }
    let code = u32::try_from(req_arg("Chr", args, 0)?.to_i64()?).map_err(|_| bad_call("invalid char code"))?;
    let ch = char::from_u32(code).ok_or_else(|| bad_call("invalid Unicode codepoint"))?;
    Ok(Variant::String(ch.to_string()))
}

fn fn_space(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() != 1 {
        return Err(arity_err("Space"));
    }
    let n = usize::try_from(req_arg("Space", args, 0)?.to_i64()?).map_err(|_| bad_call("negative Space count"))?;
    Ok(Variant::String(" ".repeat(n.min(1_000_000))))
}

fn fn_string_repeat(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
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

fn current_local_datetime() -> NaiveDateTime {
    #[cfg(not(target_arch = "wasm32"))]
    {
        chrono::Local::now().naive_local()
    }
    #[cfg(target_arch = "wasm32")]
    {
        NaiveDate::from_ymd_opt(2026, 1, 1)
            .and_then(|d| d.and_hms_opt(0, 0, 0))
            .unwrap_or_default()
    }
}

fn fn_now(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if !args.is_empty() {
        return Err(arity_err("Now"));
    }
    let dt = current_local_datetime();
    let serial = datetime_to_ole_serial(dt).ok_or_else(|| bad_call("date serial overflow"))?;
    Ok(Variant::Date(serial))
}

fn fn_date_today(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if !args.is_empty() {
        return Err(arity_err("Date"));
    }
    let d = current_local_datetime().date();
    let dt = d.and_hms_opt(0, 0, 0).ok_or_else(|| bad_call("invalid date"))?;
    let serial = datetime_to_ole_serial(dt).ok_or_else(|| bad_call("date serial overflow"))?;
    Ok(Variant::Date(serial))
}

fn fn_time_now(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if !args.is_empty() {
        return Err(arity_err("Time"));
    }
    let epoch = NaiveDate::from_ymd_opt(1899, 12, 30).ok_or_else(|| bad_call("invalid epoch"))?;
    let t = current_local_datetime().time();
    let dt = NaiveDateTime::new(epoch, t);
    let serial = datetime_to_ole_serial(dt).ok_or_else(|| bad_call("date serial overflow"))?;
    Ok(Variant::Date(serial))
}

fn fn_date_value(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() != 1 {
        return Err(arity_err("DateValue"));
    }
    let v = req_arg("DateValue", args, 0)?;
    if matches!(v, Variant::Null) {
        return Ok(Variant::Null);
    }
    let serial = v.to_date_serial()?;
    let dt = ole_serial_to_datetime(serial).ok_or_else(|| bad_call("invalid date"))?;
    let date_only = dt.date().and_hms_opt(0, 0, 0).ok_or_else(|| bad_call("invalid date"))?;
    let out = datetime_to_ole_serial(date_only).ok_or_else(|| bad_call("date serial overflow"))?;
    Ok(Variant::Date(out))
}

fn fn_time_serial(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() != 3 {
        return Err(arity_err("TimeSerial"));
    }
    let hour = req_arg("TimeSerial", args, 0)?.to_i64()?;
    let minute = req_arg("TimeSerial", args, 1)?.to_i64()?;
    let second = req_arg("TimeSerial", args, 2)?.to_i64()?;
    let total_secs = hour
        .checked_mul(3600)
        .and_then(|h| minute.checked_mul(60).and_then(|m| h.checked_add(m)))
        .and_then(|hm| hm.checked_add(second))
        .ok_or_else(|| bad_call("TimeSerial overflow"))?;
    let days = total_secs.div_euclid(86_400);
    let rem_secs = total_secs.rem_euclid(86_400) as u32;
    let epoch = NaiveDate::from_ymd_opt(1899, 12, 30).ok_or_else(|| bad_call("invalid epoch"))?;
    let date = epoch.checked_add_signed(Duration::days(days)).ok_or_else(|| bad_call("TimeSerial date overflow"))?;
    let time = NaiveTime::from_num_seconds_from_midnight_opt(rem_secs, 0).ok_or_else(|| bad_call("invalid time"))?;
    let serial = datetime_to_ole_serial(NaiveDateTime::new(date, time)).ok_or_else(|| bad_call("date serial overflow"))?;
    Ok(Variant::Date(serial))
}

fn fn_weekday(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.is_empty() || args.len() > 2 {
        return Err(arity_err("Weekday"));
    }
    let v = req_arg("Weekday", args, 0)?;
    if matches!(v, Variant::Null) {
        return Ok(Variant::Null);
    }
    let fdow = opt_arg(args, 1).map(Variant::to_i64).transpose()?.unwrap_or(1);
    if !(0..=7).contains(&fdow) {
        return Err(bad_call("Weekday firstdayofweek out of range"));
    }
    let dt = ole_serial_to_datetime(v.to_date_serial()?).ok_or_else(|| bad_call("invalid date"))?;
    let sun0 = i64::from(dt.date().weekday().num_days_from_sunday());
    let start0 = if fdow == 0 { 0 } else { fdow - 1 };
    let wd = (sun0 - start0).rem_euclid(7) + 1;
    Ok(Variant::Int(wd))
}

fn fn_date_diff(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() < 3 || args.len() > 5 {
        return Err(arity_err("DateDiff"));
    }
    let interval = req_arg("DateDiff", args, 0)?.to_vba_string()?;
    let v1 = req_arg("DateDiff", args, 1)?;
    let v2 = req_arg("DateDiff", args, 2)?;
    if matches!(v1, Variant::Null) || matches!(v2, Variant::Null) {
        return Ok(Variant::Null);
    }
    let fdow = opt_arg(args, 3).map(Variant::to_i64).transpose()?.unwrap_or(1);
    if !(0..=7).contains(&fdow) {
        return Err(bad_call("DateDiff firstdayofweek out of range"));
    }
    let dt1 = ole_serial_to_datetime(v1.to_date_serial()?).ok_or_else(|| bad_call("invalid date1"))?;
    let dt2 = ole_serial_to_datetime(v2.to_date_serial()?).ok_or_else(|| bad_call("invalid date2"))?;
    let diff = compute_date_diff(interval.trim(), dt1, dt2, fdow)?;
    Ok(Variant::Int(diff))
}

fn compute_date_diff(interval: &str, dt1: NaiveDateTime, dt2: NaiveDateTime, fdow: i64) -> Result<i64, VbaError> {
    let day_diff = dt2.date().signed_duration_since(dt1.date()).num_days();
    match interval.to_ascii_lowercase().as_str() {
        "yyyy" => Ok(i64::from(dt2.year()) - i64::from(dt1.year())),
        "q" => {
            let q1 = i64::from(dt1.year()) * 4 + i64::from((dt1.month() - 1) / 3);
            let q2 = i64::from(dt2.year()) * 4 + i64::from((dt2.month() - 1) / 3);
            Ok(q2 - q1)
        }
        "m" => {
            let m1 = i64::from(dt1.year()) * 12 + i64::from(dt1.month());
            let m2 = i64::from(dt2.year()) * 12 + i64::from(dt2.month());
            Ok(m2 - m1)
        }
        "y" | "d" => Ok(day_diff),
        "w" => Ok(day_diff / 7),
        "ww" => {
            let start0 = if fdow == 0 { 0 } else { fdow - 1 };
            let off1 = (i64::from(dt1.date().weekday().num_days_from_sunday()) - start0).rem_euclid(7);
            let off2 = (i64::from(dt2.date().weekday().num_days_from_sunday()) - start0).rem_euclid(7);
            let w1 = dt1.date().checked_sub_signed(Duration::days(off1)).ok_or_else(|| bad_call("DateDiff overflow"))?;
            let w2 = dt2.date().checked_sub_signed(Duration::days(off2)).ok_or_else(|| bad_call("DateDiff overflow"))?;
            Ok(w2.signed_duration_since(w1).num_days() / 7)
        }
        "h" => Ok(day_diff * 24 + i64::from(dt2.hour()) - i64::from(dt1.hour())),
        "n" => Ok(day_diff * 1440 + i64::from(dt2.hour() * 60 + dt2.minute()) - i64::from(dt1.hour() * 60 + dt1.minute())),
        "s" => Ok(dt2.signed_duration_since(dt1).num_seconds()),
        _ => Err(bad_call(&format!("unknown DateDiff interval `{interval}`"))),
    }
}

fn fn_str_conv(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() < 2 || args.len() > 3 {
        return Err(arity_err("StrConv"));
    }
    let v = req_arg("StrConv", args, 0)?;
    if matches!(v, Variant::Null) {
        return Ok(Variant::Null);
    }
    let s = v.to_vba_string()?;
    let conv = req_arg("StrConv", args, 1)?.to_i64()?;
    let out = match conv & 3 {
        1 => s.to_uppercase(),
        2 => s.to_lowercase(),
        3 => to_proper_case(&s),
        _ => s,
    };
    Ok(Variant::String(out))
}

fn to_proper_case(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let mut start_word = true;
    for ch in s.chars() {
        if ch.is_whitespace() {
            out.push(ch);
            start_word = true;
        } else if start_word {
            for u in ch.to_uppercase() {
                out.push(u);
            }
            start_word = false;
        } else {
            for l in ch.to_lowercase() {
                out.push(l);
            }
        }
    }
    out
}

fn fn_str_comp(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() < 2 || args.len() > 3 {
        return Err(arity_err("StrComp"));
    }
    let v1 = req_arg("StrComp", args, 0)?;
    let v2 = req_arg("StrComp", args, 1)?;
    if matches!(v1, Variant::Null) || matches!(v2, Variant::Null) {
        return Ok(Variant::Null);
    }
    let s1 = v1.to_vba_string()?;
    let s2 = v2.to_vba_string()?;
    let compare = opt_arg(args, 2).map(Variant::to_i64).transpose()?.unwrap_or(0);
    let ord = if compare == 1 {
        s1.to_lowercase().cmp(&s2.to_lowercase())
    } else {
        s1.cmp(&s2)
    };
    let n = match ord {
        std::cmp::Ordering::Less => -1,
        std::cmp::Ordering::Equal => 0,
        std::cmp::Ordering::Greater => 1,
    };
    Ok(Variant::Int(n))
}

fn fn_str_reverse(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() != 1 {
        return Err(arity_err("StrReverse"));
    }
    let s = req_arg("StrReverse", args, 0)?.to_vba_string()?;
    Ok(Variant::String(s.chars().rev().collect()))
}

fn fn_filter(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.len() < 2 || args.len() > 4 {
        return Err(arity_err("Filter"));
    }
    let arr = match req_arg("Filter", args, 0)? {
        Variant::Array(a) => a,
        _ => return Err(type_mismatch("Filter expects an array")),
    };
    let needle = req_arg("Filter", args, 1)?.to_vba_string()?;
    let include = opt_arg(args, 2).map(Variant::to_bool).transpose()?.unwrap_or(true);
    let compare = opt_arg(args, 3).map(Variant::to_i64).transpose()?.unwrap_or(0);
    let ci = compare == 1;
    let needle_cmp = if ci { needle.to_lowercase() } else { needle };

    let mut out = Vec::new();
    for item in &arr.data {
        let s = item.to_vba_string()?;
        let found = if ci { s.to_lowercase().contains(&needle_cmp) } else { s.contains(&needle_cmp) };
        if found == include {
            out.push(Variant::String(s));
        }
    }
    Ok(Variant::Array(VbaArray::new_1d(0, out)?))
}

fn fn_format(args: &[Option<Variant>]) -> Result<Variant, VbaError> {
    if args.is_empty() || args.len() > 4 {
        return Err(arity_err("Format"));
    }
    let v = req_arg("Format", args, 0)?;
    if matches!(v, Variant::Null) {
        return Ok(Variant::String(String::new()));
    }
    let fmt = opt_arg(args, 1).map(Variant::to_vba_string).transpose()?.unwrap_or_default();
    if fmt.is_empty() {
        return Ok(Variant::String(v.to_vba_string()?));
    }
    if let Some(named) = try_format_named(v, &fmt)? {
        return Ok(Variant::String(named));
    }
    if fmt == ">" {
        return Ok(Variant::String(v.to_vba_string()?.to_uppercase()));
    }
    if fmt == "<" {
        return Ok(Variant::String(v.to_vba_string()?.to_lowercase()));
    }
    if is_date_format_pattern(&fmt) {
        return Ok(Variant::String(format_date_pattern(v.to_date_serial()?, &fmt)?));
    }
    if is_numeric_format_pattern(&fmt) {
        return Ok(Variant::String(format_numeric_pattern(v.to_f64()?, &fmt)));
    }
    Ok(Variant::String(v.to_vba_string()?))
}

fn try_format_named(v: &Variant, fmt: &str) -> Result<Option<String>, VbaError> {
    let res = match fmt.trim().to_ascii_lowercase().as_str() {
        "general number" => Variant::Double(v.to_f64()?).to_vba_string()?,
        "currency" => format_numeric_pattern(v.to_f64()?, "$#,##0.00"),
        "fixed" => format_numeric_pattern(v.to_f64()?, "0.00"),
        "standard" => format_numeric_pattern(v.to_f64()?, "#,##0.00"),
        "percent" => format_numeric_pattern(v.to_f64()?, "0.00%"),
        "scientific" => format!("{:.2E}", v.to_f64()?),
        "yes/no" => if v.to_f64()? != 0.0 { "Yes" } else { "No" }.to_string(),
        "true/false" => if v.to_f64()? != 0.0 { "True" } else { "False" }.to_string(),
        "on/off" => if v.to_f64()? != 0.0 { "On" } else { "Off" }.to_string(),
        "general date" => format_vba_date(v.to_date_serial()?),
        "short date" => format_date_pattern(v.to_date_serial()?, "mm/dd/yyyy")?,
        "long date" => format_date_pattern(v.to_date_serial()?, "dddd, mmmm dd, yyyy")?,
        "short time" => format_date_pattern(v.to_date_serial()?, "hh:nn")?,
        "long time" => format_date_pattern(v.to_date_serial()?, "hh:nn:ss")?,
        _ => return Ok(None),
    };
    Ok(Some(res))
}

fn is_numeric_format_pattern(fmt: &str) -> bool {
    let mut in_quotes = false;
    let mut escaped = false;
    for ch in fmt.chars() {
        if escaped {
            escaped = false;
            continue;
        }
        if ch == '\\' && !in_quotes {
            escaped = true;
            continue;
        }
        if ch == '"' {
            in_quotes = !in_quotes;
            continue;
        }
        if !in_quotes && matches!(ch, '0' | '#' | '%') {
            return true;
        }
    }
    false
}

fn is_date_format_pattern(fmt: &str) -> bool {
    let mut in_quotes = false;
    let mut escaped = false;
    let mut has_date_token = false;
    for ch in fmt.chars() {
        if escaped {
            escaped = false;
            continue;
        }
        if ch == '\\' && !in_quotes {
            escaped = true;
            continue;
        }
        if ch == '"' {
            in_quotes = !in_quotes;
            continue;
        }
        if !in_quotes {
            if matches!(ch, '0' | '#' | '%') {
                return false;
            }
            if matches!(ch.to_ascii_lowercase(), 'y' | 'm' | 'd' | 'h' | 'n' | 's') {
                has_date_token = true;
            }
        }
    }
    has_date_token
}

fn split_format_sections(pattern: &str) -> Vec<&str> {
    let mut sections = Vec::new();
    let mut start = 0usize;
    let mut in_quotes = false;
    let bytes = pattern.as_bytes();
    let mut i = 0usize;
    while i < bytes.len() {
        match bytes[i] {
            b'"' => in_quotes = !in_quotes,
            b'\\' if !in_quotes => i += 1,
            b';' if !in_quotes => {
                sections.push(&pattern[start..i]);
                start = i + 1;
            }
            _ => {}
        }
        i += 1;
    }
    sections.push(&pattern[start..]);
    sections
}

fn format_numeric_pattern(value: f64, pattern: &str) -> String {
    let sections = split_format_sections(pattern);
    let (sec, explicit_neg_sign) = if sections.len() >= 3 && value == 0.0 {
        (sections[2], false)
    } else if sections.len() >= 2 && value < 0.0 {
        (sections[1], false)
    } else {
        (sections[0], value < 0.0)
    };
    let (prefix, core, suffix, is_percent) = parse_numeric_section(sec);
    let mut mag = value.abs();
    if is_percent {
        mag *= 100.0;
    }
    let (int_pat, frac_pat) = core.split_once('.').unwrap_or((core.as_str(), ""));
    let has_comma = int_pat.contains(',');
    let min_int = int_pat.chars().filter(|&c| c == '0').count();
    let max_frac = frac_pat.chars().filter(|&c| matches!(c, '0' | '#')).count();
    let min_frac = frac_pat.chars().filter(|&c| c == '0').count();

    let rounded = format!("{mag:.max_frac$}");
    let (raw_int, raw_frac) = rounded.split_once('.').unwrap_or((rounded.as_str(), ""));
    let mut frac_out = raw_frac.to_string();
    while frac_out.len() > min_frac && frac_out.ends_with('0') {
        frac_out.pop();
    }
    let mut int_out = if raw_int == "0" && min_int == 0 && !frac_out.is_empty() {
        String::new()
    } else {
        raw_int.to_string()
    };
    if int_out.len() < min_int {
        let pad = "0".repeat(min_int - int_out.len());
        int_out = format!("{pad}{int_out}");
    }
    if has_comma {
        int_out = insert_thousands_commas(&int_out);
    }

    let mut out = String::new();
    if explicit_neg_sign && mag != 0.0 {
        out.push('-');
    }
    out.push_str(&prefix);
    out.push_str(&int_out);
    if !frac_out.is_empty() {
        out.push('.');
        out.push_str(&frac_out);
    }
    out.push_str(&suffix);
    out
}

fn parse_numeric_section(sec: &str) -> (String, String, String, bool) {
    let chars: Vec<char> = sec.chars().collect();
    let mut first_num: Option<usize> = None;
    let mut last_num: Option<usize> = None;
    let mut in_quotes = false;
    let mut is_percent = false;
    for (idx, &ch) in chars.iter().enumerate() {
        if ch == '"' {
            in_quotes = !in_quotes;
            continue;
        }
        if !in_quotes {
            if ch == '%' {
                is_percent = true;
            }
            if matches!(ch, '0' | '#' | '.') {
                if first_num.is_none() {
                    first_num = Some(idx);
                }
                last_num = Some(idx);
            }
        }
    }
    let (Some(lo), Some(hi)) = (first_num, last_num) else {
        return (strip_format_quotes(sec), String::new(), String::new(), is_percent);
    };
    let prefix: String = chars[..lo].iter().collect();
    let core: String = chars[lo..=hi].iter().collect();
    let suffix: String = chars[hi + 1..].iter().collect();
    (strip_format_quotes(&prefix), core, strip_format_quotes(&suffix), is_percent)
}

fn strip_format_quotes(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let mut escaped = false;
    for ch in s.chars() {
        if escaped {
            out.push(ch);
            escaped = false;
        } else if ch == '\\' {
            escaped = true;
        } else if ch != '"' {
            out.push(ch);
        }
    }
    out
}

fn insert_thousands_commas(digits: &str) -> String {
    if digits.len() <= 3 {
        return digits.to_string();
    }
    let mut out = String::with_capacity(digits.len() + digits.len() / 3);
    for (idx, ch) in digits.chars().enumerate() {
        let rem = digits.len() - idx;
        if idx > 0 && rem.is_multiple_of(3) {
            out.push(',');
        }
        out.push(ch);
    }
    out
}

fn has_ampm_marker(pattern: &str) -> bool {
    let lower = pattern.to_ascii_lowercase();
    lower.contains("am/pm") || lower.contains("a/p")
}

fn next_specifier_is_second(chars: &[char], from: usize) -> bool {
    let mut i = from;
    while i < chars.len() {
        let c = chars[i].to_ascii_lowercase();
        if c == 's' {
            return true;
        }
        if c.is_ascii_alphabetic() {
            return false;
        }
        i += 1;
    }
    false
}

fn format_date_pattern(serial: f64, pattern: &str) -> Result<String, VbaError> {
    let dt = ole_serial_to_datetime(serial).ok_or_else(|| bad_call("date out of range"))?;
    let use_12h = has_ampm_marker(pattern);
    let chars: Vec<char> = pattern.chars().collect();
    let mut out = String::with_capacity(pattern.len() + 8);
    let mut i = 0usize;
    let mut prev_was_hour = false;

    while i < chars.len() {
        if chars[i] == '"' {
            i += 1;
            while i < chars.len() && chars[i] != '"' {
                out.push(chars[i]);
                i += 1;
            }
            if i < chars.len() {
                i += 1;
            }
            continue;
        }
        if chars[i] == '\\' && i + 1 < chars.len() {
            out.push(chars[i + 1]);
            i += 2;
            continue;
        }
        if let Some(advance) = try_emit_ampm(&chars[i..], dt, &mut out) {
            i += advance;
            prev_was_hour = false;
            continue;
        }
        let lower = chars[i].to_ascii_lowercase();
        if matches!(lower, 'y' | 'm' | 'd' | 'h' | 'n' | 's') {
            let start = i;
            while i < chars.len() && chars[i].to_ascii_lowercase() == lower {
                i += 1;
            }
            let len = i - start;
            let as_minute = lower == 'm' && len <= 2 && (prev_was_hour || next_specifier_is_second(&chars, i));
            emit_date_token(dt, lower, len, use_12h, as_minute, &mut out);
            prev_was_hour = lower == 'h';
            continue;
        }
        let ch = chars[i];
        out.push(ch);
        if ch != ':' && !ch.is_whitespace() {
            prev_was_hour = false;
        }
        i += 1;
    }
    Ok(out)
}

fn try_emit_ampm(rest: &[char], dt: NaiveDateTime, out: &mut String) -> Option<usize> {
    let is_pm = dt.hour() >= 12;
    if rest.len() >= 5 {
        let s5: String = rest[..5].iter().collect();
        if s5.eq_ignore_ascii_case("am/pm") {
            let lower_case = rest[0].is_ascii_lowercase();
            out.push_str(match (is_pm, lower_case) {
                (false, false) => "AM",
                (true, false) => "PM",
                (false, true) => "am",
                (true, true) => "pm",
            });
            return Some(5);
        }
    }
    if rest.len() >= 3 {
        let s3: String = rest[..3].iter().collect();
        if s3.eq_ignore_ascii_case("a/p") {
            let lower_case = rest[0].is_ascii_lowercase();
            out.push_str(match (is_pm, lower_case) {
                (false, false) => "A",
                (true, false) => "P",
                (false, true) => "a",
                (true, true) => "p",
            });
            return Some(3);
        }
    }
    None
}

fn emit_date_token(dt: NaiveDateTime, kind: char, len: usize, use_12h: bool, as_minute: bool, out: &mut String) {
    match kind {
        'y' => {
            if len >= 4 {
                out.push_str(&format!("{:04}", dt.year()));
            } else {
                out.push_str(&format!("{:02}", dt.year().rem_euclid(100)));
            }
        }
        'm' if as_minute => {
            if len >= 2 {
                out.push_str(&format!("{:02}", dt.minute()));
            } else {
                out.push_str(&dt.minute().to_string());
            }
        }
        'm' => match len {
            1 => out.push_str(&dt.month().to_string()),
            2 => out.push_str(&format!("{:02}", dt.month())),
            3 => out.push_str(&dt.format("%b").to_string()),
            _ => out.push_str(&dt.format("%B").to_string()),
        },
        'd' => match len {
            1 => out.push_str(&dt.day().to_string()),
            2 => out.push_str(&format!("{:02}", dt.day())),
            3 => out.push_str(&dt.format("%a").to_string()),
            _ => out.push_str(&dt.format("%A").to_string()),
        },
        'h' => {
            let h = if use_12h { dt.hour12().1 } else { dt.hour() };
            if len >= 2 {
                out.push_str(&format!("{h:02}"));
            } else {
                out.push_str(&h.to_string());
            }
        }
        'n' => {
            if len >= 2 {
                out.push_str(&format!("{:02}", dt.minute()));
            } else {
                out.push_str(&dt.minute().to_string());
            }
        }
        's' => {
            if len >= 2 {
                out.push_str(&format!("{:02}", dt.second()));
            } else {
                out.push_str(&dt.second().to_string());
            }
        }
        _ => {}
    }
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
        assert_eq!(lookup_constant("vbTab"), Some(Variant::String("\t".into())));
        assert_eq!(lookup_constant("vbCr"), Some(Variant::String("\r".into())));
        assert_eq!(lookup_constant("vbLf"), Some(Variant::String("\n".into())));
        assert_eq!(lookup_constant("vbCrLf"), Some(Variant::String("\r\n".into())));
        assert_eq!(lookup_constant("vbNewLine"), Some(Variant::String("\r\n".into())));
        assert_eq!(lookup_constant("vbNullString"), Some(Variant::String(String::new())));
        assert_eq!(lookup_constant("xlAscending"), Some(Variant::Int(1)));
        assert_eq!(lookup_constant("xlDescending"), Some(Variant::Int(2)));
        assert_eq!(lookup_constant("xlYes"), Some(Variant::Int(1)));
        assert_eq!(lookup_constant("xlNo"), Some(Variant::Int(2)));
        assert_eq!(lookup_constant("xlGuess"), Some(Variant::Int(0)));
        Ok(())
    }

    #[test]
    fn format_numeric_and_date_patterns() -> Result<(), Box<dyn std::error::Error>> {
        assert_eq!(call("Format", vec![Variant::Double(3.1), Variant::String("0.00".into())])?, Variant::String("3.10".into()));
        assert_eq!(call("Format", vec![Variant::Double(1234567.6), Variant::String("#,##0".into())])?, Variant::String("1,234,568".into()));
        assert_eq!(call("Format", vec![Variant::Double(0.256), Variant::String("0%".into())])?, Variant::String("26%".into()));
        assert_eq!(call("Format", vec![Variant::Double(1234.5), Variant::String("Currency".into())])?, Variant::String("$1,234.50".into()));
        assert_eq!(call("Format", vec![Variant::Double(-1234.5), Variant::String("Currency".into())])?, Variant::String("-$1,234.50".into()));

        let dt = Variant::Date(parse_vba_date("2026-03-05 14:05:09").ok_or("date")?);
        assert_eq!(call("Format", vec![dt.clone(), Variant::String("yyyy-mm-dd".into())])?, Variant::String("2026-03-05".into()));
        assert_eq!(call("Format", vec![dt.clone(), Variant::String("mm/dd/yyyy".into())])?, Variant::String("03/05/2026".into()));
        assert_eq!(call("Format", vec![dt.clone(), Variant::String("dd/mm/yyyy".into())])?, Variant::String("05/03/2026".into()));
        assert_eq!(call("Format", vec![dt.clone(), Variant::String("hh:nn:ss".into())])?, Variant::String("14:05:09".into()));
        assert_eq!(call("Format", vec![dt, Variant::String("h:nn AM/PM".into())])?, Variant::String("2:05 PM".into()));
        Ok(())
    }

    #[test]
    fn date_diff_date_value_time_serial_weekday_and_now() -> Result<(), Box<dyn std::error::Error>> {
        let d1 = Variant::Date(parse_vba_date("2024-01-15").ok_or("d1")?);
        let d2 = Variant::Date(parse_vba_date("2026-03-20").ok_or("d2")?);
        assert_eq!(call("DateDiff", vec![Variant::String("yyyy".into()), d1.clone(), d2.clone()])?, Variant::Int(2));
        assert_eq!(call("DateDiff", vec![Variant::String("m".into()), d1.clone(), d2.clone()])?, Variant::Int(26));
        assert_eq!(call("DateDiff", vec![Variant::String("q".into()), d1.clone(), d2.clone()])?, Variant::Int(8));
        let jan1 = Variant::Date(parse_vba_date("2026-01-01").ok_or("jan1")?);
        let jan10 = Variant::Date(parse_vba_date("2026-01-10").ok_or("jan10")?);
        assert_eq!(call("DateDiff", vec![Variant::String("d".into()), jan1.clone(), jan10.clone()])?, Variant::Int(9));
        assert_eq!(call("DateDiff", vec![Variant::String("w".into()), jan1, jan10])?, Variant::Int(1));

        // 2026-03-15 is a Sunday -> Weekday=1 (vbSunday), 7 (vbMonday).
        let sun = Variant::Date(parse_vba_date("2026-03-15").ok_or("sun")?);
        assert_eq!(call("Weekday", vec![sun.clone()])?, Variant::Int(1));
        assert_eq!(call("Weekday", vec![sun, Variant::Int(2)])?, Variant::Int(7));

        let dv = call("DateValue", vec![Variant::String("2026-03-05 14:30:00".into())])?;
        assert_eq!(dv, Variant::Date(parse_vba_date("2026-03-05").ok_or("dv")?));

        let ts = call("TimeSerial", vec![Variant::Int(14), Variant::Int(30), Variant::Int(15)])?;
        assert_eq!(call("Hour", vec![ts.clone()])?, Variant::Int(14));
        assert_eq!(call("Minute", vec![ts.clone()])?, Variant::Int(30));
        assert_eq!(call("Second", vec![ts])?, Variant::Int(15));

        assert!(matches!(call("Now", vec![])?, Variant::Date(_)));
        assert!(matches!(call("Date", vec![])?, Variant::Date(d) if d.fract() == 0.0));
        assert!(matches!(call("Time", vec![])?, Variant::Date(t) if (0.0..1.0).contains(&t)));
        Ok(())
    }

    #[test]
    fn strings_math_predicates_choose_switch_filter_and_radix() -> Result<(), Box<dyn std::error::Error>> {
        assert_eq!(call("StrConv", vec![Variant::String("hELLo wORLD".into()), Variant::Int(3)])?, Variant::String("Hello World".into()));
        assert_eq!(call("StrComp", vec![Variant::String("abc".into()), Variant::String("ABC".into()), Variant::Int(1)])?, Variant::Int(0));
        assert_eq!(call("StrComp", vec![Variant::String("a".into()), Variant::String("b".into())])?, Variant::Int(-1));
        assert_eq!(call("StrReverse", vec![Variant::String("GridCraft".into())])?, Variant::String("tfarCdirG".into()));

        assert_eq!(call("IsDate", vec![Variant::String("2026-01-01".into())])?, Variant::Bool(true));
        assert_eq!(call("IsDate", vec![Variant::String("not-a-date".into())])?, Variant::Bool(false));
        assert_eq!(call("VarType", vec![Variant::String("hi".into())])?, Variant::Int(8));
        assert_eq!(call("VarType", vec![Variant::Bool(true)])?, Variant::Int(11));
        assert_eq!(call("TypeName", vec![Variant::Double(1.5)])?, Variant::String("Double".into()));
        assert_eq!(call("TypeName", vec![Variant::Int(5)])?, Variant::String("Long".into()));

        let exp1 = call("Exp", vec![Variant::Double(1.0)])?.to_f64()?;
        assert!((exp1 - std::f64::consts::E).abs() < 1e-12);
        let ln_e = call("Log", vec![Variant::Double(std::f64::consts::E)])?.to_f64()?;
        assert!((ln_e - 1.0).abs() < 1e-12);
        assert!(call("Sin", vec![Variant::Double(0.0)])?.to_f64()?.abs() < 1e-12);
        assert!((call("Cos", vec![Variant::Double(0.0)])?.to_f64()? - 1.0).abs() < 1e-12);
        assert!(call("Tan", vec![Variant::Double(0.0)])?.to_f64()?.abs() < 1e-12);
        assert!((call("Atn", vec![Variant::Double(1.0)])?.to_f64()? - std::f64::consts::FRAC_PI_4).abs() < 1e-12);

        assert_eq!(
            call("Choose", vec![Variant::Int(2), Variant::String("a".into()), Variant::String("b".into()), Variant::String("c".into())])?,
            Variant::String("b".into())
        );
        assert_eq!(call("Choose", vec![Variant::Int(5), Variant::String("a".into())])?, Variant::Null);
        assert_eq!(
            call("Switch", vec![Variant::Bool(false), Variant::Int(1), Variant::Bool(true), Variant::Int(2)])?,
            Variant::Int(2)
        );

        let arr = call("Array", vec![Variant::String("Apple".into()), Variant::String("banana".into()), Variant::String("Apricot".into())])?;
        let filtered = call("Filter", vec![arr.clone(), Variant::String("ap".into()), Variant::Bool(true), Variant::Int(1)])?;
        assert_eq!(call("Join", vec![filtered, Variant::String(",".into())])?, Variant::String("Apple,Apricot".into()));
        let excluded = call("Filter", vec![arr, Variant::String("ap".into()), Variant::Bool(false), Variant::Int(1)])?;
        assert_eq!(call("Join", vec![excluded, Variant::String(",".into())])?, Variant::String("banana".into()));

        assert_eq!(call("Hex", vec![Variant::Int(255)])?, Variant::String("FF".into()));
        assert_eq!(call("Hex", vec![Variant::Int(-1)])?, Variant::String("FFFFFFFF".into()));
        assert_eq!(call("Oct", vec![Variant::Int(64)])?, Variant::String("100".into()));
        Ok(())
    }
}
