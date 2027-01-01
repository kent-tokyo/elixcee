//! Walks through nested records and their array fields: `a(1).inner(2).x`.

use super::*;
use crate::parser::PathStep;

/// A [`PathStep`] with its indices evaluated.
pub(super) enum Step {
    Field(String),
    Index(Vec<i64>),
}

/// The steps as the path of a ByRef target: `#1.items.#2,0`.
pub(super) fn encode(steps: &[Step]) -> String {
    let text: Vec<String> = steps
        .iter()
        .map(|step| match step {
            Step::Field(name) => name.clone(),
            Step::Index(indices) => {
                let indices: Vec<String> = indices.iter().map(i64::to_string).collect();
                format!("#{}", indices.join(","))
            }
        })
        .collect();
    text.join(".")
}

pub(super) fn decode(path: &str) -> Vec<Step> {
    path.split('.')
        .map(|part| match part.strip_prefix('#') {
            Some(indices) => {
                Step::Index(indices.split(',').filter_map(|i| i.parse().ok()).collect())
            }
            None => Step::Field(part.to_string()),
        })
        .collect()
}

fn element_index(array: &Variant, indices: &[i64]) -> Result<usize, String> {
    let index = match array {
        Variant::VbaArray(array) => array.linear_index(indices).ok(),
        Variant::Array(values) => indices
            .first()
            .and_then(|&i| usize::try_from(i).ok())
            .filter(|&i| indices.len() == 1 && i < values.len()),
        _ => return Err("Type mismatch: not an array".to_string()),
    };
    index.ok_or_else(|| "Subscript out of range".to_string())
}

pub(super) fn walk<'a>(mut value: &'a Variant, steps: &[Step]) -> Result<&'a Variant, String> {
    for step in steps {
        value = match step {
            Step::Field(name) => match value {
                Variant::Record(fields) => fields
                    .get(name)
                    .ok_or_else(|| format!("'{name}' is not a member of the record"))?,
                _ => return Err(format!("'.{name}' needs a record")),
            },
            Step::Index(indices) => {
                let index = element_index(value, indices)?;
                match value {
                    Variant::VbaArray(array) => &array.elements[index],
                    Variant::Array(values) => &values[index],
                    _ => unreachable!("checked by element_index"),
                }
            }
        };
    }
    Ok(value)
}

pub(super) fn store(target: &mut Variant, steps: &[Step], value: Variant) -> Result<(), String> {
    let Some((step, rest)) = steps.split_first() else {
        *target = value;
        return Ok(());
    };
    match step {
        Step::Field(name) => match target {
            // A missing member is added, as other record writes do.
            Variant::Record(fields) => {
                let field = fields.entry(name.clone()).or_insert(Variant::Empty);
                store(field, rest, value)
            }
            _ => Err(format!("'.{name}' needs a record")),
        },
        Step::Index(indices) => {
            let index = element_index(target, indices)?;
            match target {
                Variant::VbaArray(array) => store(&mut array.elements[index], rest, value),
                Variant::Array(values) => store(&mut values[index], rest, value),
                _ => unreachable!("checked by element_index"),
            }
        }
    }
}

impl<X: Backend> Engine<X> {
    pub(super) fn resolve_path(&mut self, path: &[PathStep]) -> Result<Vec<Step>, String> {
        path.iter()
            .map(|step| match step {
                PathStep::Field(name) => Ok(Step::Field(name.clone())),
                PathStep::Index(args) => Ok(Step::Index(self.eval_array_indices(args)?)),
                #[allow(unreachable_patterns)]
                _ => Err("unsupported record path".to_string()),
            })
            .collect()
    }

    pub(super) fn record_path_get(&mut self, var: &str, steps: &[Step]) -> Result<Variant, String> {
        let root = self.variables.get(var).or_else(|| {
            self.module_variable_key(var)
                .and_then(|key| self.vba.module_variables.get(&key))
        });
        let root = root.ok_or_else(|| format!("'{var}' is not a record"))?;
        walk(root, steps).cloned()
    }

    pub(super) fn record_path_set(
        &mut self,
        var: &str,
        steps: &[Step],
        value: Variant,
    ) -> Result<(), String> {
        let root = match self.module_variable_key(var) {
            Some(key) if !self.variables.contains_key(var) => {
                self.vba.module_variables.get_mut(&key)
            }
            _ => self.variables.get_mut(var),
        };
        let root = root.ok_or_else(|| format!("'{var}' is not a record"))?;
        store(root, steps, value)
    }

    /// The ByRef target of a record path passed to a procedure.
    pub(super) fn record_path_byref_target(
        &mut self,
        var: &str,
        path: &[PathStep],
    ) -> Result<String, String> {
        let steps = self.resolve_path(path)?;
        self.record_path_get(var, &steps)?;
        let owner = if self.variables.contains_key(var) {
            format!("l:{var}")
        } else {
            let (scope, name) = self
                .module_variable_key(var)
                .ok_or_else(|| format!("'{var}' is not a record"))?;
            format!("m:{}:{name}", scope.unwrap_or_default())
        };
        Ok(format!("{BYREF_RECORD_PREFIX}{owner}|{}", encode(&steps)))
    }
}
