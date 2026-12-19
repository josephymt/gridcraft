//! Pure-Rust built-in COM-lite objects: `Collection`, `Scripting.Dictionary`, and `VBScript.RegExp`.

use regex::RegexBuilder;

use crate::error::VbaError;
use crate::variant::{ObjectHandle, Variant, VbaArray};

/// High-bit tag distinguishing VM-owned built-in objects from host-owned [`ObjectHandle`]s.
pub const BUILTIN_OBJECT_TAG: u64 = 1u64 << 63;

/// Evaluated optional named or positional call argument passed to built-in objects.
pub(crate) type NamedArg = (Option<String>, Option<Variant>);

fn err_runtime(number: u32, message: impl Into<String>) -> VbaError {
    VbaError::Runtime { number, message: message.into() }
}

fn arity_err(name: &str) -> VbaError {
    err_runtime(450, format!("wrong number of arguments for `{name}`"))
}

struct CollectionEntry {
    key: Option<String>,
    value: Variant,
}

#[derive(Default)]
struct VbaCollection {
    entries: Vec<CollectionEntry>,
}

#[derive(Default)]
struct VbaDictionary {
    entries: Vec<(Variant, Variant)>,
    compare_mode: i64,
}

#[derive(Default)]
struct VbaRegExp {
    pattern: String,
    global: bool,
    ignore_case: bool,
    multiline: bool,
}

struct RegExpMatch {
    value: String,
    first_index: i64,
    length: i64,
    sub_matches: ObjectHandle,
}

enum BuiltinObj {
    Collection(VbaCollection),
    Dictionary(VbaDictionary),
    RegExp(VbaRegExp),
    MatchCollection(Vec<ObjectHandle>),
    Match(RegExpMatch),
    SubMatches(Vec<Variant>),
}

/// Arena storing VM-owned built-in objects (`Collection`, `Scripting.Dictionary`, `VBScript.RegExp`).
#[derive(Default)]
pub(crate) struct BuiltinObjects {
    objects: Vec<BuiltinObj>,
}

impl BuiltinObjects {
    pub(crate) fn new() -> Self {
        Self::default()
    }

    pub(crate) fn is_builtin(handle: ObjectHandle) -> bool {
        (handle.0 & BUILTIN_OBJECT_TAG) != 0
    }

    fn alloc(&mut self, obj: BuiltinObj) -> ObjectHandle {
        self.objects.push(obj);
        ObjectHandle(BUILTIN_OBJECT_TAG | (self.objects.len() as u64))
    }

    fn index_of(&self, handle: ObjectHandle) -> Result<usize, VbaError> {
        if !Self::is_builtin(handle) {
            return Err(err_runtime(424, "not a built-in object handle"));
        }
        let raw = handle.0 & !BUILTIN_OBJECT_TAG;
        usize::try_from(raw)
            .ok()
            .and_then(|n| n.checked_sub(1))
            .filter(|&idx| idx < self.objects.len())
            .ok_or_else(|| err_runtime(424, "invalid built-in object handle"))
    }

    pub(crate) fn new_collection(&mut self) -> ObjectHandle {
        self.alloc(BuiltinObj::Collection(VbaCollection::default()))
    }

    pub(crate) fn new_dictionary(&mut self) -> ObjectHandle {
        self.alloc(BuiltinObj::Dictionary(VbaDictionary::default()))
    }

    pub(crate) fn new_regexp(&mut self) -> ObjectHandle {
        self.alloc(BuiltinObj::RegExp(VbaRegExp::default()))
    }

    pub(crate) fn default_value(&self, handle: ObjectHandle) -> Result<Variant, VbaError> {
        let idx = self.index_of(handle)?;
        match &self.objects[idx] {
            BuiltinObj::Match(m) => Ok(Variant::String(m.value.clone())),
            _ => Err(err_runtime(438, "built-in object does not support default value property")),
        }
    }

    /// Returns `true` when an argument to a built-in method should preserve `Variant::Object`
    /// rather than coercing to its default `.Value` property (e.g. the item stored in a Collection/Dictionary).
    pub(crate) fn arg_keeps_object(&self, handle: ObjectHandle, member: &str, pos_idx: usize, arg_name: Option<&str>) -> bool {
        if !member.eq_ignore_ascii_case("add") {
            return false;
        }
        if let Some(name) = arg_name {
            return name.eq_ignore_ascii_case("item");
        }
        let Ok(idx) = self.index_of(handle) else {
            return false;
        };
        match &self.objects[idx] {
            BuiltinObj::Collection(_) => pos_idx == 0,
            BuiltinObj::Dictionary(_) => pos_idx == 1,
            _ => false,
        }
    }

    pub(crate) fn iter_items(&self, handle: ObjectHandle) -> Result<Vec<Variant>, VbaError> {
        let idx = self.index_of(handle)?;
        match &self.objects[idx] {
            BuiltinObj::Collection(c) => Ok(c.entries.iter().map(|e| e.value.clone()).collect()),
            BuiltinObj::Dictionary(d) => Ok(d.entries.iter().map(|(k, _)| k.clone()).collect()),
            BuiltinObj::MatchCollection(ms) => Ok(ms.iter().copied().map(Variant::Object).collect()),
            BuiltinObj::SubMatches(sm) => Ok(sm.clone()),
            _ => Err(err_runtime(438, "object does not support For Each iteration")),
        }
    }

    pub(crate) fn get_default_indexed(&mut self, handle: ObjectHandle, args: &[Variant]) -> Result<Variant, VbaError> {
        let wrapped: Vec<(Option<String>, Option<Variant>)> = args.iter().cloned().map(|v| (None, Some(v))).collect();
        self.get_or_call(handle, "item", &wrapped)
    }

    pub(crate) fn set_default_indexed(&mut self, handle: ObjectHandle, args: &[Variant], value: Variant) -> Result<(), VbaError> {
        self.set_property(handle, "item", args, value)
    }

    pub(crate) fn set_property(&mut self, handle: ObjectHandle, member: &str, args: &[Variant], value: Variant) -> Result<(), VbaError> {
        let idx = self.index_of(handle)?;
        let lower = member.to_ascii_lowercase();
        match &mut self.objects[idx] {
            BuiltinObj::Dictionary(dict) => dict_set_property(dict, &lower, args, value),
            BuiltinObj::RegExp(re) => regexp_set_property(re, &lower, args, value),
            _ => Err(err_runtime(438, format!("property assignment `{member}` not supported on built-in object"))),
        }
    }

    pub(crate) fn get_or_call(
        &mut self,
        handle: ObjectHandle,
        member: &str,
        args: &[(Option<String>, Option<Variant>)],
    ) -> Result<Variant, VbaError> {
        let idx = self.index_of(handle)?;
        let lower = member.to_ascii_lowercase();
        match &self.objects[idx] {
            BuiltinObj::RegExp(_) if lower == "execute" => self.regexp_execute(idx, args),
            BuiltinObj::Match(m) if lower == "submatches" => {
                let sub_handle = m.sub_matches;
                if args.is_empty() {
                    Ok(Variant::Object(sub_handle))
                } else {
                    self.get_or_call(sub_handle, "item", args)
                }
            }
            _ => match &mut self.objects[idx] {
                BuiltinObj::Collection(col) => collection_dispatch(col, &lower, args),
                BuiltinObj::Dictionary(dict) => dict_dispatch(dict, &lower, args),
                BuiltinObj::RegExp(re) => regexp_dispatch(re, &lower, args),
                BuiltinObj::MatchCollection(ms) => match_collection_dispatch(ms, &lower, args),
                BuiltinObj::Match(m) => match_dispatch(m, &lower, args),
                BuiltinObj::SubMatches(sm) => submatches_dispatch(sm, &lower, args),
            },
        }
    }

    fn regexp_execute(&mut self, idx: usize, args: &[(Option<String>, Option<Variant>)]) -> Result<Variant, VbaError> {
        let [text_arg] = resolve_named_args(["source"], args)?;
        let text = text_arg.ok_or_else(|| arity_err("RegExp.Execute"))?.to_vba_string()?;
        let (re, global) = match &self.objects[idx] {
            BuiltinObj::RegExp(r) => (compile_regexp(r)?, r.global),
            _ => return Err(err_runtime(424, "expected RegExp object")),
        };
        let mut match_handles = Vec::new();
        let captures: Vec<_> = if global { re.captures_iter(&text).collect() } else { re.captures(&text).into_iter().collect() };
        for caps in captures {
            let Some(m) = caps.get(0) else {
                continue;
            };
            let first_index = text[..m.start()].chars().count() as i64;
            let length = m.as_str().chars().count() as i64;
            let mut sub_vals = Vec::with_capacity(caps.len().saturating_sub(1));
            for i in 1..caps.len() {
                match caps.get(i) {
                    Some(g) => sub_vals.push(Variant::String(g.as_str().to_string())),
                    None => sub_vals.push(Variant::Empty),
                }
            }
            let sub_handle = self.alloc(BuiltinObj::SubMatches(sub_vals));
            let match_handle = self.alloc(BuiltinObj::Match(RegExpMatch {
                value: m.as_str().to_string(),
                first_index,
                length,
                sub_matches: sub_handle,
            }));
            match_handles.push(match_handle);
        }
        Ok(Variant::Object(self.alloc(BuiltinObj::MatchCollection(match_handles))))
    }
}

fn resolve_named_args<const N: usize>(
    names: [&str; N],
    args: &[(Option<String>, Option<Variant>)],
) -> Result<[Option<Variant>; N], VbaError> {
    let mut slots: [Option<Variant>; N] = std::array::from_fn(|_| None);
    for (pos_idx, (opt_name, opt_val)) in args.iter().enumerate() {
        let target = if let Some(name) = opt_name {
            names
                .iter()
                .position(|n| n.eq_ignore_ascii_case(name))
                .ok_or_else(|| err_runtime(448, format!("named argument `{name}` not found")))?
        } else {
            if pos_idx >= N {
                return Err(err_runtime(450, "wrong number of arguments"));
            }
            pos_idx
        };
        if let Some(val) = opt_val {
            slots[target] = Some(val.clone());
        }
    }
    Ok(slots)
}

fn collection_dispatch(col: &mut VbaCollection, lower: &str, args: &[(Option<String>, Option<Variant>)]) -> Result<Variant, VbaError> {
    match lower {
        "add" => {
            collection_add(col, args)?;
            Ok(Variant::Empty)
        }
        "item" => {
            let [idx_arg] = resolve_named_args(["index"], args)?;
            let key_or_idx = idx_arg.ok_or_else(|| arity_err("Collection.Item"))?;
            let pos = resolve_collection_pos(&col.entries, &key_or_idx)?;
            Ok(col.entries[pos].value.clone())
        }
        "remove" => {
            let [idx_arg] = resolve_named_args(["index"], args)?;
            let key_or_idx = idx_arg.ok_or_else(|| arity_err("Collection.Remove"))?;
            let pos = resolve_collection_pos(&col.entries, &key_or_idx)?;
            col.entries.remove(pos);
            Ok(Variant::Empty)
        }
        "count" => {
            if !args.is_empty() {
                return Err(arity_err("Collection.Count"));
            }
            Ok(Variant::Int(col.entries.len() as i64))
        }
        _ => Err(err_runtime(438, format!("Collection does not support `{lower}`"))),
    }
}

fn collection_add(col: &mut VbaCollection, args: &[(Option<String>, Option<Variant>)]) -> Result<(), VbaError> {
    let [item_opt, key_opt, before_opt, after_opt] = resolve_named_args(["item", "key", "before", "after"], args)?;
    let value = item_opt.ok_or_else(|| err_runtime(449, "Collection.Add requires Item argument"))?;
    let key = match key_opt {
        Some(Variant::Empty) | None => None,
        Some(v) => {
            let k = v.to_vba_string()?;
            if col.entries.iter().any(|e| e.key.as_deref().is_some_and(|ek| ek.eq_ignore_ascii_case(&k))) {
                return Err(err_runtime(457, format!("key `{k}` is already associated with an element of this collection")));
            }
            Some(k)
        }
    };
    let before = before_opt.filter(|v| !matches!(v, Variant::Empty));
    let after = after_opt.filter(|v| !matches!(v, Variant::Empty));
    if before.is_some() && after.is_some() {
        return Err(err_runtime(5, "Collection.Add cannot specify both Before and After"));
    }
    let entry = CollectionEntry { key, value };
    if let Some(b) = before {
        let pos = resolve_collection_pos(&col.entries, &b)?;
        col.entries.insert(pos, entry);
    } else if let Some(a) = after {
        let pos = resolve_collection_pos(&col.entries, &a)?;
        col.entries.insert(pos + 1, entry);
    } else {
        col.entries.push(entry);
    }
    Ok(())
}

fn resolve_collection_pos(entries: &[CollectionEntry], idx: &Variant) -> Result<usize, VbaError> {
    if let Variant::String(s) = idx {
        return entries
            .iter()
            .position(|e| e.key.as_deref().is_some_and(|k| k.eq_ignore_ascii_case(s)))
            .ok_or_else(|| err_runtime(5, format!("key `{s}` not found in Collection")));
    }
    let n = idx.to_i64()?;
    if n < 1 || (n as usize) > entries.len() {
        return Err(err_runtime(9, "Collection index out of range"));
    }
    Ok((n - 1) as usize)
}

fn dict_keys_equal(a: &Variant, b: &Variant, compare_mode: i64) -> bool {
    match (a, b) {
        (Variant::String(sa), Variant::String(sb)) => {
            if compare_mode == 1 {
                if sa.is_ascii() && sb.is_ascii() {
                    sa.eq_ignore_ascii_case(sb)
                } else {
                    sa.to_lowercase() == sb.to_lowercase()
                }
            } else {
                sa == sb
            }
        }
        (Variant::Int(x), Variant::Double(y)) => (*x as f64) == *y,
        (Variant::Double(x), Variant::Int(y)) => *x == (*y as f64),
        _ => a == b,
    }
}

fn dict_find(dict: &VbaDictionary, key: &Variant) -> Option<usize> {
    dict.entries.iter().position(|(k, _)| dict_keys_equal(k, key, dict.compare_mode))
}

fn dict_dispatch(dict: &mut VbaDictionary, lower: &str, args: &[(Option<String>, Option<Variant>)]) -> Result<Variant, VbaError> {
    match lower {
        "add" => {
            let [k_opt, v_opt] = resolve_named_args(["key", "item"], args)?;
            let key = k_opt.ok_or_else(|| arity_err("Dictionary.Add"))?;
            let val = v_opt.ok_or_else(|| arity_err("Dictionary.Add"))?;
            if dict_find(dict, &key).is_some() {
                return Err(err_runtime(457, "this key is already associated with an element of this dictionary"));
            }
            dict.entries.push((key, val));
            Ok(Variant::Empty)
        }
        "item" => {
            let [k_opt] = resolve_named_args(["key"], args)?;
            let key = k_opt.ok_or_else(|| arity_err("Dictionary.Item"))?;
            Ok(dict_find(dict, &key).map_or(Variant::Empty, |i| dict.entries[i].1.clone()))
        }
        "exists" => {
            let [k_opt] = resolve_named_args(["key"], args)?;
            let key = k_opt.ok_or_else(|| arity_err("Dictionary.Exists"))?;
            Ok(Variant::Bool(dict_find(dict, &key).is_some()))
        }
        "remove" => {
            let [k_opt] = resolve_named_args(["key"], args)?;
            let key = k_opt.ok_or_else(|| arity_err("Dictionary.Remove"))?;
            let pos = dict_find(dict, &key).ok_or_else(|| err_runtime(32811, "dictionary key not found"))?;
            dict.entries.remove(pos);
            Ok(Variant::Empty)
        }
        "removeall" => {
            if !args.is_empty() {
                return Err(arity_err("Dictionary.RemoveAll"));
            }
            dict.entries.clear();
            Ok(Variant::Empty)
        }
        "count" => {
            if !args.is_empty() {
                return Err(arity_err("Dictionary.Count"));
            }
            Ok(Variant::Int(dict.entries.len() as i64))
        }
        "comparemode" => {
            if !args.is_empty() {
                return Err(arity_err("Dictionary.CompareMode"));
            }
            Ok(Variant::Int(dict.compare_mode))
        }
        "keys" => dict_slice_prop(&dict.entries, args, true),
        "items" => dict_slice_prop(&dict.entries, args, false),
        _ => Err(err_runtime(438, format!("Scripting.Dictionary does not support `{lower}`"))),
    }
}

fn dict_slice_prop(entries: &[(Variant, Variant)], args: &[(Option<String>, Option<Variant>)], want_keys: bool) -> Result<Variant, VbaError> {
    let pick = |pair: &(Variant, Variant)| if want_keys { pair.0.clone() } else { pair.1.clone() };
    if args.is_empty() {
        let items: Vec<Variant> = entries.iter().map(pick).collect();
        return Ok(Variant::Array(VbaArray::new_1d(0, items)?));
    }
    if args.len() == 1
        && let Some(idx_val) = &args[0].1
    {
        let idx = usize::try_from(idx_val.to_i64()?).map_err(|_| err_runtime(9, "subscript out of range"))?;
        return entries.get(idx).map(pick).ok_or_else(|| err_runtime(9, "subscript out of range"));
    }
    Err(arity_err(if want_keys { "Dictionary.Keys" } else { "Dictionary.Items" }))
}

fn dict_set_property(dict: &mut VbaDictionary, lower: &str, args: &[Variant], value: Variant) -> Result<(), VbaError> {
    match lower {
        "item" => {
            let key = args.first().ok_or_else(|| arity_err("Dictionary.Item"))?;
            if let Some(pos) = dict_find(dict, key) {
                dict.entries[pos].1 = value;
            } else {
                dict.entries.push((key.clone(), value));
            }
            Ok(())
        }
        "key" => {
            let old_key = args.first().ok_or_else(|| arity_err("Dictionary.Key"))?;
            let pos = dict_find(dict, old_key).ok_or_else(|| err_runtime(32811, "dictionary key not found"))?;
            if let Some(existing) = dict_find(dict, &value)
                && existing != pos
            {
                return Err(err_runtime(457, "this key is already associated with an element of this dictionary"));
            }
            dict.entries[pos].0 = value;
            Ok(())
        }
        "comparemode" => {
            if !args.is_empty() {
                return Err(arity_err("Dictionary.CompareMode"));
            }
            let mode = value.to_i64()?;
            if !matches!(mode, 0..=2) {
                return Err(err_runtime(5, "invalid Dictionary CompareMode"));
            }
            dict.compare_mode = mode;
            Ok(())
        }
        _ => Err(err_runtime(438, format!("Scripting.Dictionary cannot assign `{lower}`"))),
    }
}

fn compile_regexp(re: &VbaRegExp) -> Result<regex::Regex, VbaError> {
    RegexBuilder::new(&re.pattern)
        .case_insensitive(re.ignore_case)
        .multi_line(re.multiline)
        .build()
        .map_err(|e| err_runtime(5017, format!("RegExp syntax error: {e}")))
}

fn regexp_dispatch(re: &VbaRegExp, lower: &str, args: &[(Option<String>, Option<Variant>)]) -> Result<Variant, VbaError> {
    match lower {
        "pattern" => Ok(Variant::String(re.pattern.clone())),
        "global" => Ok(Variant::Bool(re.global)),
        "ignorecase" => Ok(Variant::Bool(re.ignore_case)),
        "multiline" => Ok(Variant::Bool(re.multiline)),
        "test" => {
            let [src_opt] = resolve_named_args(["source"], args)?;
            let text = src_opt.ok_or_else(|| arity_err("RegExp.Test"))?.to_vba_string()?;
            Ok(Variant::Bool(compile_regexp(re)?.is_match(&text)))
        }
        "replace" => {
            let [src_opt, repl_opt] = resolve_named_args(["source", "replace"], args)?;
            let text = src_opt.ok_or_else(|| arity_err("RegExp.Replace"))?.to_vba_string()?;
            let repl = repl_opt.ok_or_else(|| arity_err("RegExp.Replace"))?.to_vba_string()?;
            let compiled = compile_regexp(re)?;
            let rust_repl = translate_vbscript_replacement(&repl);
            let out = if re.global {
                compiled.replace_all(&text, rust_repl.as_str()).into_owned()
            } else {
                compiled.replace(&text, rust_repl.as_str()).into_owned()
            };
            Ok(Variant::String(out))
        }
        _ => Err(err_runtime(438, format!("VBScript.RegExp does not support `{lower}`"))),
    }
}

fn regexp_set_property(re: &mut VbaRegExp, lower: &str, args: &[Variant], value: Variant) -> Result<(), VbaError> {
    if !args.is_empty() {
        return Err(arity_err("RegExp property"));
    }
    match lower {
        "pattern" => re.pattern = value.to_vba_string()?,
        "global" => re.global = value.to_bool()?,
        "ignorecase" => re.ignore_case = value.to_bool()?,
        "multiline" => re.multiline = value.to_bool()?,
        _ => return Err(err_runtime(438, format!("VBScript.RegExp cannot assign `{lower}`"))),
    }
    Ok(())
}

fn translate_vbscript_replacement(repl: &str) -> String {
    let chars: Vec<char> = repl.chars().collect();
    let mut out = String::with_capacity(repl.len());
    let mut i = 0usize;
    while i < chars.len() {
        if chars[i] == '$' && i + 1 < chars.len() {
            match chars[i + 1] {
                '$' => {
                    out.push_str("$$");
                    i += 2;
                }
                '&' => {
                    out.push_str("${0}");
                    i += 2;
                }
                c if c.is_ascii_digit() => {
                    let start = i + 1;
                    let mut end = start + 1;
                    if end < chars.len() && chars[end].is_ascii_digit() {
                        end += 1;
                    }
                    out.push_str("${");
                    for &d in &chars[start..end] {
                        out.push(d);
                    }
                    out.push('}');
                    i = end;
                }
                _ => {
                    out.push('$');
                    i += 1;
                }
            }
        } else {
            out.push(chars[i]);
            i += 1;
        }
    }
    out
}

fn match_collection_dispatch(
    handles: &[ObjectHandle],
    lower: &str,
    args: &[(Option<String>, Option<Variant>)],
) -> Result<Variant, VbaError> {
    match lower {
        "count" => Ok(Variant::Int(handles.len() as i64)),
        "item" => {
            let [idx_opt] = resolve_named_args(["index"], args)?;
            let idx = usize::try_from(idx_opt.ok_or_else(|| arity_err("MatchCollection.Item"))?.to_i64()?)
                .map_err(|_| err_runtime(9, "MatchCollection index out of range"))?;
            handles.get(idx).copied().map(Variant::Object).ok_or_else(|| err_runtime(9, "MatchCollection index out of range"))
        }
        _ => Err(err_runtime(438, format!("MatchCollection does not support `{lower}`"))),
    }
}

fn match_dispatch(m: &RegExpMatch, lower: &str, args: &[(Option<String>, Option<Variant>)]) -> Result<Variant, VbaError> {
    if !args.is_empty() {
        return Err(arity_err("Match property"));
    }
    match lower {
        "value" => Ok(Variant::String(m.value.clone())),
        "firstindex" => Ok(Variant::Int(m.first_index)),
        "length" => Ok(Variant::Int(m.length)),
        _ => Err(err_runtime(438, format!("Match does not support `{lower}`"))),
    }
}

fn submatches_dispatch(items: &[Variant], lower: &str, args: &[(Option<String>, Option<Variant>)]) -> Result<Variant, VbaError> {
    match lower {
        "count" => Ok(Variant::Int(items.len() as i64)),
        "item" => {
            let [idx_opt] = resolve_named_args(["index"], args)?;
            let idx = usize::try_from(idx_opt.ok_or_else(|| arity_err("SubMatches.Item"))?.to_i64()?)
                .map_err(|_| err_runtime(9, "SubMatches index out of range"))?;
            items.get(idx).cloned().ok_or_else(|| err_runtime(9, "SubMatches index out of range"))
        }
        _ => Err(err_runtime(438, format!("SubMatches does not support `{lower}`"))),
    }
}
