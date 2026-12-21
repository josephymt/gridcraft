//! Metadata registry for User-Defined Functions (UDFs) exposed to worksheet formulas.

use std::collections::HashMap;

/// Signature metadata for a registered User-Defined Function (such as a VBA `Public Function`).
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct UdfSpec {
    pub name: String,
    pub module: String,
    pub min_args: usize,
    pub max_args: usize,
}

impl UdfSpec {
    /// Returns `true` if calling this UDF with `arg_count` arguments is valid.
    pub fn accepts(&self, arg_count: usize) -> bool {
        arg_count >= self.min_args && arg_count <= self.max_args && arg_count <= 255
    }
}

/// Case-insensitive registry of workbook UDFs.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct UdfRegistry {
    specs: Vec<UdfSpec>,
    index: HashMap<String, usize>,
}

impl UdfRegistry {
    pub fn new() -> Self {
        Self::default()
    }

    pub fn register(&mut self, spec: UdfSpec) {
        let key = spec.name.to_ascii_uppercase();
        if let Some(&existing) = self.index.get(&key) {
            self.specs[existing] = spec;
        } else {
            let idx = self.specs.len();
            self.specs.push(spec);
            self.index.insert(key, idx);
        }
    }

    pub fn lookup(&self, name: &str) -> Option<&UdfSpec> {
        let key = name.trim().to_ascii_uppercase();
        self.index.get(&key).and_then(|&idx| self.specs.get(idx))
    }

    pub fn iter(&self) -> impl Iterator<Item = &UdfSpec> {
        self.specs.iter()
    }

    pub fn is_empty(&self) -> bool {
        self.specs.is_empty()
    }

    pub fn len(&self) -> usize {
        self.specs.len()
    }
}

#[cfg(test)]
mod tests {
    use super::{UdfRegistry, UdfSpec};

    #[test]
    fn registry_looks_up_case_insensitively() {
        let mut reg = UdfRegistry::new();
        reg.register(UdfSpec { name: "MyTax".into(), module: "Module1".into(), min_args: 1, max_args: 2 });
        let found = reg.lookup("mytax");
        assert!(found.is_some_and(|s| s.name == "MyTax" && s.accepts(1) && s.accepts(2) && !s.accepts(3)));
    }
}
