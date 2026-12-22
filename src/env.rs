//! Environment и таблица на процедурите.
//!
//! - `Env` е стек от обхвати (scopes). Променливите се търсят от вътрешния
//!   навън; `Dim` дефинира в текущия scope.
//! - `ProcedureTable` пази всички `Sub`/`Function` по име (lowercase ключ,
//!   защото VBA не е case-sensitive).

use std::collections::HashMap;

use crate::ast::ProcedureDef;
use crate::error::{VbaError, VbaResult};
use crate::value::VbaValue;

#[derive(Debug, Default)]
pub struct Env {
    scopes: Vec<HashMap<String, VbaValue>>,
}

impl Env {
    pub fn new() -> Self {
        Env {
            scopes: vec![HashMap::new()],
        }
    }

    pub fn push_scope(&mut self) {
        self.scopes.push(HashMap::new());
    }

    pub fn pop_scope(&mut self) {
        self.scopes.pop();
    }

    /// Дефинира променлива в текущия (най-вътрешен) scope.
    pub fn define(&mut self, name: &str, value: VbaValue) {
        let key = name.to_lowercase();
        self.scopes.last_mut().unwrap().insert(key, value);
    }

    /// Присвоява: ако променливата съществува в някой scope — там,
    /// иначе в текущия.
    pub fn assign(&mut self, name: &str, value: VbaValue) {
        let key = name.to_lowercase();
        for scope in self.scopes.iter_mut().rev() {
            if scope.contains_key(&key) {
                scope.insert(key, value);
                return;
            }
        }
        self.scopes.last_mut().unwrap().insert(key, value);
    }

    pub fn get(&self, name: &str) -> Option<&VbaValue> {
        let key = name.to_lowercase();
        for scope in self.scopes.iter().rev() {
            if let Some(v) = scope.get(&key) {
                return Some(v);
            }
        }
        None
    }

    /// Вземи стойност или Empty, ако липсва (VBA default за undeclared —
    /// ако `Option Explicit` липсва).
    pub fn get_or_empty(&self, name: &str) -> VbaValue {
        self.get(name).cloned().unwrap_or(VbaValue::Empty)
    }
}

#[derive(Debug, Clone)]
pub struct Procedure {
    pub def: ProcedureDef,
}

#[derive(Debug, Default)]
pub struct ProcedureTable {
    map: HashMap<String, Procedure>,
}

impl ProcedureTable {
    pub fn new() -> Self {
        ProcedureTable {
            map: HashMap::new(),
        }
    }

    pub fn add(&mut self, def: ProcedureDef) {
        let key = def.name.to_lowercase();
        self.map.insert(key, Procedure { def });
    }

    /// Регистрира процедура с **квалифициран** ключ (напр. `clsCounter.Get`),
    /// за да не се смесват методите на различни класове.
    pub fn add_qualified(&mut self, key: &str, def: ProcedureDef) {
        self.map.insert(key.to_lowercase(), Procedure { def });
    }

    pub fn get(&self, name: &str) -> Option<&Procedure> {
        self.map.get(&name.to_lowercase())
    }

    pub fn contains(&self, name: &str) -> bool {
        self.map.contains_key(&name.to_lowercase())
    }

    /// Имената на всички процедури (за debug/тестове).
    pub fn names(&self) -> Vec<String> {
        self.map.values().map(|p| p.def.name.clone()).collect()
    }
}

/// Помощна функция за вдигане на run-time грешка.
pub fn runtime_err<T>(msg: impl Into<String>) -> VbaResult<T> {
    Err(VbaError::runtime(msg))
}
