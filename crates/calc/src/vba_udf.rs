//! Integration between `gridcraft-vba` and `gridcraft-calc`: compiles public VBA UDFs into
//! [`UdfRegistry`], converts `Value` <-> `Variant`, provides a read-only [`VbaHost`], and
//! evaluates worksheet UDF calls safely under the VM instruction budget.

use gridcraft_core::{Array, CellError, CellRef, RangeRef, Value};
use gridcraft_functions::{UdfRegistry, UdfSpec};
use gridcraft_model::{VbaProject, Workbook};
use gridcraft_vba::{ObjectHandle, Variant, VbaArray, VbaError, VbaHost, VbaProgram, VmConfig, eval_udf};

/// Compiled VBA program and registered worksheet UDFs cached per calculation pass.
#[derive(Clone, Debug)]
pub struct VbaUdfCache {
    pub program: VbaProgram,
    pub registry: UdfRegistry,
}

impl VbaUdfCache {
    /// Compiles a workbook's [`VbaProject`] into a [`VbaProgram`] and [`UdfRegistry`].
    pub fn compile(project: &VbaProject) -> Self {
        let program = match VbaProgram::compile_project(project) {
            Ok(prog) => prog,
            Err(_) => {
                let valid_modules = project.modules.iter().filter(|m| gridcraft_vba::parse_module(&m.source).is_ok()).cloned().collect();
                let filtered = VbaProject::from_source_modules(valid_modules);
                VbaProgram::compile_project(&filtered).unwrap_or_else(|_| VbaProgram::empty())
            }
        };
        let mut registry = UdfRegistry::new();
        for udf in program.public_udfs() {
            registry.register(UdfSpec { name: udf.name, module: udf.module, min_args: udf.min_args, max_args: udf.max_args });
        }
        Self { program, registry }
    }
}

/// Builds the [`UdfRegistry`] of all public VBA `Function` procedures in `wb`.
pub fn vba_udf_registry(wb: &Workbook) -> UdfRegistry {
    wb.vba_project.as_deref().map_or_else(UdfRegistry::new, |p| VbaUdfCache::compile(p).registry)
}

/// Converts a spreadsheet [`Value`] into a VBA [`Variant`].
pub fn value_to_variant(v: &Value) -> Variant {
    match v {
        Value::Empty => Variant::Empty,
        Value::Bool(b) => Variant::Bool(*b),
        Value::Number(n) => Variant::Double(*n),
        Value::Text(s) => Variant::String(s.to_string()),
        Value::Error(e) => Variant::Error(e.code()),
        Value::Array(arr) => {
            let bounds = vec![(1, arr.rows as i64), (1, arr.cols as i64)];
            let data = arr.data.iter().map(value_to_variant).collect();
            VbaArray::with_bounds(bounds, data).map_or(Variant::Error(3), Variant::Array)
        }
    }
}

/// Converts a VBA [`Variant`] back into a spreadsheet [`Value`].
pub fn variant_to_value(v: Variant) -> Value {
    match v {
        Variant::Empty => Value::Number(0.0),
        Variant::Bool(b) => Value::Bool(b),
        Variant::Int(i) => Value::number(i as f64),
        Variant::Double(d) | Variant::Date(d) => {
            if d.is_finite() {
                Value::number(d)
            } else {
                Value::Error(CellError::Num)
            }
        }
        Variant::String(s) => Value::text(s),
        Variant::Error(code) => Value::Error(error_from_code(code)),
        Variant::Array(arr) => array_to_value(arr),
        Variant::Null | Variant::Object(_) => Value::Error(CellError::Value),
    }
}

fn error_from_code(code: u32) -> CellError {
    match code {
        1 => CellError::Null,
        2 | 11 => CellError::Div0,
        3 => CellError::Value,
        4 => CellError::Ref,
        5 => CellError::Name,
        6 => CellError::Num,
        7 => CellError::NA,
        8 => CellError::GettingData,
        9 => CellError::Spill,
        14 => CellError::Calc,
        15 => CellError::Circ,
        _ => CellError::Value,
    }
}

fn array_to_value(arr: VbaArray) -> Value {
    match *arr.bounds.as_slice() {
        [(lo, hi)] => {
            let cols = usize::try_from((hi - lo + 1).max(0)).unwrap_or(0);
            if cols == 0 {
                return Value::Error(CellError::Value);
            }
            let data = arr.data.into_iter().map(variant_to_value).collect();
            Array::new(1, cols, data).map(Value::from).unwrap_or(Value::Error(CellError::Value))
        }
        [(r_lo, r_hi), (c_lo, c_hi)] => {
            let rows = usize::try_from((r_hi - r_lo + 1).max(0)).unwrap_or(0);
            let cols = usize::try_from((c_hi - c_lo + 1).max(0)).unwrap_or(0);
            let data = arr.data.into_iter().map(variant_to_value).collect();
            Array::new(rows, cols, data).map(Value::from).unwrap_or(Value::Error(CellError::Value))
        }
        _ => Value::Error(CellError::Value),
    }
}

/// Evaluates a public VBA UDF against a read-only [`Workbook`] host.
pub fn eval_vba_udf(cache: &VbaUdfCache, wb: &Workbook, sheet: usize, name: &str, args: &[Value]) -> Value {
    let vba_args: Vec<Variant> = args.iter().map(value_to_variant).collect();
    let mut host = CalcUdfHost::new(wb, sheet);
    match eval_udf(&cache.program, &mut host, name, &vba_args, VmConfig::default()) {
        Ok(result) => variant_to_value(result),
        Err(VbaError::BudgetExceeded(_) | VbaError::CallDepthExceeded(_)) => Value::Error(CellError::Calc),
        Err(VbaError::Runtime { number: 11, .. }) => Value::Error(CellError::Div0),
        Err(_) => Value::Error(CellError::Value),
    }
}

#[derive(Clone, Copy)]
enum CalcObj {
    Workbook,
    Sheet(usize),
    Range { sheet: usize, range: RangeRef },
}

/// Read-only [`VbaHost`] exposed to worksheet UDFs so they can read `Range` / `Cells` safely.
struct CalcUdfHost<'w> {
    wb: &'w Workbook,
    active_sheet: usize,
    objects: Vec<CalcObj>,
}

impl<'w> CalcUdfHost<'w> {
    fn new(wb: &'w Workbook, active_sheet: usize) -> Self {
        Self { wb, active_sheet, objects: Vec::new() }
    }

    fn push_obj(&mut self, obj: CalcObj) -> ObjectHandle {
        self.objects.push(obj);
        ObjectHandle(self.objects.len() as u64)
    }

    fn get_obj(&self, handle: ObjectHandle) -> Option<CalcObj> {
        usize::try_from(handle.0).ok().and_then(|i| i.checked_sub(1)).and_then(|i| self.objects.get(i)).copied()
    }

    fn resolve_sheet(&self, parent: Option<ObjectHandle>) -> usize {
        match parent.and_then(|h| self.get_obj(h)) {
            Some(CalcObj::Sheet(si) | CalcObj::Range { sheet: si, .. }) => si,
            _ => self.active_sheet,
        }
    }
}

impl VbaHost for CalcUdfHost<'_> {
    fn active_workbook(&mut self) -> Result<ObjectHandle, VbaError> {
        Ok(self.push_obj(CalcObj::Workbook))
    }

    fn active_sheet(&mut self) -> Result<ObjectHandle, VbaError> {
        Ok(self.push_obj(CalcObj::Sheet(self.active_sheet)))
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
        .ok_or_else(|| VbaError::Runtime { number: 9, message: "worksheet not found".into() })?;
        Ok(self.push_obj(CalcObj::Sheet(si)))
    }

    fn range(&mut self, sheet: Option<ObjectHandle>, arg1: &Variant, arg2: Option<&Variant>) -> Result<ObjectHandle, VbaError> {
        let si = self.resolve_sheet(sheet);
        let invalid = || VbaError::Runtime { number: 1004, message: "invalid range address".into() };
        let parsed = if let Some(a2) = arg2 {
            let r1 = RangeRef::parse(&arg1.to_vba_string()?).ok_or_else(invalid)?;
            let r2 = RangeRef::parse(&a2.to_vba_string()?).ok_or_else(invalid)?;
            r1.union(&r2)
        } else {
            let text = arg1.to_vba_string()?;
            if let Some((sh_name, addr)) = text.split_once('!') {
                let s = self
                    .wb
                    .sheet_index(sh_name.trim_matches('\''))
                    .ok_or_else(|| VbaError::Runtime { number: 9, message: "sheet not found".into() })?;
                let r = RangeRef::parse(addr).ok_or_else(invalid)?;
                return Ok(self.push_obj(CalcObj::Range { sheet: s, range: r }));
            }
            RangeRef::parse(&text).ok_or_else(invalid)?
        };
        Ok(self.push_obj(CalcObj::Range { sheet: si, range: parsed }))
    }

    fn cells(&mut self, sheet: Option<ObjectHandle>, row: Option<&Variant>, col: Option<&Variant>) -> Result<ObjectHandle, VbaError> {
        let si = self.resolve_sheet(sheet);
        let r = row.map(Variant::to_i64).transpose()?.unwrap_or(1);
        let c = col.map(Variant::to_i64).transpose()?.unwrap_or(1);
        if r < 1 || c < 1 {
            return Err(VbaError::Runtime { number: 1004, message: "Cells row/column must be >= 1".into() });
        }
        let cell = CellRef::new((r - 1) as u32, (c - 1) as u32);
        Ok(self.push_obj(CalcObj::Range { sheet: si, range: RangeRef::cell(cell) }))
    }

    fn get_property(&mut self, object: ObjectHandle, member: &str, _args: &[Variant]) -> Result<Variant, VbaError> {
        let Some(obj) = self.get_obj(object) else {
            return Err(VbaError::Runtime { number: 424, message: "invalid host object".into() });
        };
        let lower = member.to_ascii_lowercase();
        match (obj, lower.as_str()) {
            (CalcObj::Sheet(si), "name") => {
                let name = self.wb.sheet(si).map(|s| s.name.clone()).unwrap_or_default();
                Ok(Variant::String(name))
            }
            (CalcObj::Range { sheet, range }, "value" | "value2") => read_range_value(self.wb, sheet, range),
            (CalcObj::Range { range, .. }, "row") => Ok(Variant::Int(i64::from(range.start.row) + 1)),
            (CalcObj::Range { range, .. }, "column") => Ok(Variant::Int(i64::from(range.start.col) + 1)),
            (CalcObj::Range { range, .. }, "count") => Ok(Variant::Int(i64::from(range.height()) * i64::from(range.width()))),
            _ => Err(VbaError::HostUnsupported(format!("read-only UDF host does not support `{member}`"))),
        }
    }
}

fn read_range_value(wb: &Workbook, sheet: usize, range: RangeRef) -> Result<Variant, VbaError> {
    let Some(sh) = wb.sheet(sheet) else {
        return Err(VbaError::Runtime { number: 9, message: "worksheet not found".into() });
    };
    if range.is_single() {
        return Ok(value_to_variant(&sh.value(range.start)));
    }
    let rows = range.height() as usize;
    let cols = range.width() as usize;
    if rows.saturating_mul(cols) > 1_000_000 {
        return Err(VbaError::Runtime { number: 7, message: "range too large".into() });
    }
    let mut data = Vec::with_capacity(rows * cols);
    for c in range.iter() {
        data.push(value_to_variant(&sh.value(c)));
    }
    Ok(Variant::Array(VbaArray::with_bounds(vec![(1, rows as i64), (1, cols as i64)], data)?))
}

#[cfg(test)]
mod tests {
    use std::sync::Arc;

    use gridcraft_core::{CellError, CellRef, Value};
    use gridcraft_model::{Cell, Formula, MacroTrust, ModuleKind, VbaModule, VbaProject, Workbook};

    use super::vba_udf_registry;
    use crate::recalc::Calc;

    fn wb_with_vba(source: &str, trust: MacroTrust) -> Workbook {
        let mut wb = Workbook::new();
        let proj = VbaProject::from_source_modules(vec![VbaModule {
            name: "Module1".into(),
            stream_name: "Module1".into(),
            kind: ModuleKind::Standard,
            source: source.into(),
        }]);
        wb.vba_project = Some(Arc::new(proj));
        wb.set_macro_trust(trust);
        wb
    }

    #[test]
    fn public_udfs_require_trust_and_recalculate_through_dependency_graph() -> Result<(), Box<dyn std::error::Error>> {
        let src = r#"
Public Function Taxed(amount As Double, Optional rate As Double = 0.25) As Double
    Taxed = amount * (1 + rate)
End Function

Private Function HiddenFn(x As Double) As Double
    HiddenFn = x + 1
End Function
"#;
        let a1 = CellRef::parse("A1").ok_or("bad ref")?;
        let b1 = CellRef::parse("B1").ok_or("bad ref")?;
        let c1 = CellRef::parse("C1").ok_or("bad ref")?;
        let d1 = CellRef::parse("D1").ok_or("bad ref")?;

        // Untrusted workbook refuses VBA UDF execution (#BLOCKED!)
        let mut wb = wb_with_vba(src, MacroTrust::Untrusted);
        let reg = vba_udf_registry(&wb);
        assert!(reg.lookup("Taxed").is_some());
        assert!(reg.lookup("HiddenFn").is_none());

        let sh = wb.sheet_mut(0).ok_or("missing sheet")?;
        sh.set_value(a1, Value::Number(100.0));
        sh.set_cell(b1, Cell::formula(Formula::new("Taxed(A1)")));
        sh.set_cell(c1, Cell::formula(Formula::new("B1 * 2")));
        sh.set_cell(d1, Cell::formula(Formula::new("HiddenFn(A1)")));

        let mut calc = Calc::new();
        calc.recalc_all(&mut wb);
        assert_eq!(wb.sheet(0).ok_or("s")?.value(b1), Value::Error(CellError::Blocked));
        assert_eq!(wb.sheet(0).ok_or("s")?.value(d1), Value::Error(CellError::Name));

        // Trust macros -> UDF evaluates and propagates downstream
        wb.set_macro_trust(MacroTrust::Trusted);
        calc.recalc_all(&mut wb);
        assert_eq!(wb.sheet(0).ok_or("s")?.value(b1), Value::Number(125.0));
        assert_eq!(wb.sheet(0).ok_or("s")?.value(c1), Value::Number(250.0));
        assert_eq!(wb.sheet(0).ok_or("s")?.value(d1), Value::Error(CellError::Name));

        // Mutate A1 -> incremental dependency graph recalculation updates B1 and C1
        wb.sheet_mut(0).ok_or("s")?.set_value(a1, Value::Number(200.0));
        calc.cells_changed(&mut wb, &[(0, a1)]);
        assert_eq!(wb.sheet(0).ok_or("s")?.value(b1), Value::Number(250.0));
        assert_eq!(wb.sheet(0).ok_or("s")?.value(c1), Value::Number(500.0));
        Ok(())
    }

    #[test]
    fn range_udf_and_budget_exceeded_work_end_to_end() -> Result<(), Box<dyn std::error::Error>> {
        let src = r#"
Public Function SumPositive(rng) As Double
    Dim v, acc As Double
    acc = 0
    For Each v In rng
        If v > 0 Then acc = acc + v
    Next v
    SumPositive = acc
End Function

Public Function Endless() As Long
    On Error Resume Next
    Do
        Endless = Endless + 1
    Loop
End Function
"#;
        let mut wb = wb_with_vba(src, MacroTrust::Trusted);
        let sh = wb.sheet_mut(0).ok_or("s")?;
        sh.set_value(CellRef::parse("A1").ok_or("bad ref")?, Value::Number(-5.0));
        sh.set_value(CellRef::parse("A2").ok_or("bad ref")?, Value::Number(10.0));
        sh.set_value(CellRef::parse("A3").ok_or("bad ref")?, Value::Number(15.0));
        let b1 = CellRef::parse("B1").ok_or("bad ref")?;
        let b2 = CellRef::parse("B2").ok_or("bad ref")?;
        sh.set_cell(b1, Cell::formula(Formula::new("SumPositive(A1:A3)")));
        sh.set_cell(b2, Cell::formula(Formula::new("Endless()")));

        let mut calc = Calc::new();
        calc.recalc_all(&mut wb);
        assert_eq!(wb.sheet(0).ok_or("s")?.value(b1), Value::Number(25.0));
        assert_eq!(wb.sheet(0).ok_or("s")?.value(b2), Value::Error(CellError::Calc));
        Ok(())
    }
}
