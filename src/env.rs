//! Environment и таблица на процедурите.
//!
//! - `Env` е стек от обхвати (scopes) — **със слотове по референция**.
//! - `ProcedureTable` пази всички `Sub`/`Function` по име (lowercase ключ,
//!   защото VBA не е case-sensitive).
//!
//! ## Защо променливата е `Rc<RefCell<VbaValue>>`, а не `VbaValue`
//!
//! VBA променливите са **слотове**: `Sub AddLot(ByRef b As Variant)` получава
//! *слота* на аргумента, не негово копие. Затова `b = 10` и `ReDim b(5)`
//! се виждат от викащия. С `HashMap<String, VbaValue>` всяко assign пишеше
//! само в локалното копие и промяната **изчезваше без грешка** (тихо грешен
//! резултат — `qty=0` вместо `10`).
//!
//! С `Rc<RefCell<VbaValue>>`:
//! * `assign` пише в **слота**, значи всички, които го сочат, го виждат;
//! * `ReDim`/`Set x = …` (запис на цялата променлива) също стига до викащия;
//! * обхватите вътре в процедура (`If`, `For`, `With`) виждат външните слотове
//!   (VBA няма block scope за `Dim`).
//!
//! Това е същият механизъм, който вече се ползва за масивите
//! (`VbaArray = Rc<RefCell<VbaArrayData>>`) — не се въвежда нов модел на паметта.

use std::cell::RefCell;
use std::collections::HashMap;
use std::rc::Rc;

use crate::ast::ProcedureDef;
use crate::error::{VbaError, VbaResult};
use crate::value::VbaValue;

/// Една променлива: слот, който може да се споделя (ByRef).
pub type Slot = Rc<RefCell<VbaValue>>;

/// Нов слот с дадена стойност.
pub fn new_slot(v: VbaValue) -> Slot {
    Rc::new(RefCell::new(v))
}

#[derive(Debug, Default)]
pub struct Env {
    /// Стек от обхвати. `scopes[0]` е **глобалният** (module-level `Dim`,
    /// `Public x`) — той се вижда от всяка процедура. Всеки `Sub`/`Function`
    /// добавя още два: свой `Local` обхват и вътрешен за аргументите.
    scopes: Vec<HashMap<String, Slot>>,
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

    /// Дефинира променлива в текущия (най-вътрешен) scope с **нов слот**.
    pub fn define(&mut self, name: &str, value: VbaValue) {
        self.define_slot(name, new_slot(value));
    }

    /// Дефинира променлива в текущия scope със **съществуващ** слот.
    ///
    /// Това е `ByRef`: параметърът и викащият аргумент сочат един и същ слот.
    pub fn define_slot(&mut self, name: &str, slot: Slot) {
        let key = name.to_lowercase();
        self.scopes.last_mut().unwrap().insert(key, slot);
    }

    /// Присвоява: ако променливата съществува в някой scope — в **нейния
    /// слот** (значи промяната се вижда от всички, които я сочат, включително
    /// ByRef викащия), иначе дефинира нова в текущия scope.
    pub fn assign(&mut self, name: &str, value: VbaValue) {
        let key = name.to_lowercase();
        for scope in self.scopes.iter().rev() {
            if let Some(slot) = scope.get(&key) {
                *slot.borrow_mut() = value;
                return;
            }
        }
        self.scopes.last_mut().unwrap().insert(key, new_slot(value));
    }

    /// Слотът на име (за ByRef връзване на аргумент).
    pub fn slot(&self, name: &str) -> Option<Slot> {
        let key = name.to_lowercase();
        self.scopes.iter().rev().find_map(|s| s.get(&key)).cloned()
    }

    pub fn get(&self, name: &str) -> Option<std::cell::Ref<'_, VbaValue>> {
        let key = name.to_lowercase();
        // Търсим в самите обхвати (не през `slot()`, който клонира `Rc`-то —
        // `Ref` не може да живее по-дълго от `Rc`-то, което го държи).
        for scope in self.scopes.iter().rev() {
            if let Some(slot) = scope.get(&key) {
                return Some(slot.borrow());
            }
        }
        None
    }

    /// Копие на стойността или Empty, ако липсва (VBA default за undeclared —
    /// ако `Option Explicit` липсва).
    pub fn get_or_empty(&self, name: &str) -> VbaValue {
        self.get(name).map(|v| v.clone()).unwrap_or(VbaValue::Empty)
    }

    /// Копие на стойността (клониран `VbaValue`), ако променливата съществува.
    ///
    /// Почти навсякъде в интерпретатора е нужно точно това — затова е
    /// отделен метод, за да не се пише `.cloned()` на `Ref`.
    pub fn value(&self, name: &str) -> Option<VbaValue> {
        self.get(name).map(|v| v.clone())
    }

    /// Брой обхвати в стека (за диагностика).
    pub fn depth(&self) -> usize {
        self.scopes.len()
    }
}

#[derive(Debug, Clone)]
pub struct Procedure {
    pub def: ProcedureDef,
}

#[derive(Debug, Default)]
pub struct ProcedureTable {
    map: HashMap<String, Procedure>,
    /// Имена, декларирани **повече от веднъж** (Excel: `Ambiguous name
    /// detected` — compile error). Пазим първото и последното, за да може
    /// съобщението да е конкретно.
    ///
    /// Преди `add` презаписваше тихо: два `Public Function Total()` в един
    /// файл даваха резултата на втория, без грешка и без lint предупреждение.
    /// Реален ефект: след конкатенация два модула с по един `RunAll()` —
    /// CSV тестовете **не се изпълниха изобщо** и отчетът показа успех.
    pub duplicates: Vec<String>,
}

impl ProcedureTable {
    pub fn new() -> Self {
        ProcedureTable {
            map: HashMap::new(),
            duplicates: Vec::new(),
        }
    }

    pub fn add(&mut self, def: ProcedureDef) {
        let key = def.name.to_lowercase();
        // ⚠️ `Property Get` + `Property Let`/`Set` с еднакво име НЕ са
        // дубликат: в Excel това е едно свойство с два достъпа — единственият
        // начин за read/write property. Затова сравняваме и ВИДА.
        // (Преди всяко повторено име се броеше за дубликат и всеки клас с
        // `Property Get` + `Property Let` не можеше нито да се линтва, нито
        // да се пусне — B13 в доклада.)
        if let Some(existing) = self.map.get(&key) {
            if existing.def.kind == def.kind {
                self.duplicates.push(def.name.clone());
            }
        }
        self.map.insert(key, Procedure { def });
    }

    /// Регистрира процедура с **квалифициран** ключ (напр. `clsCounter.Get`),
    /// за да не се смесват методите на различни класове.
    ///
    /// Ключовете на Property Get/Let/Set вече имат суфикс (`::get`/`::let`/
    /// `::set`), значи не се сблъскват — тук сравнението по вид е излишно, но
    /// е безвредно и пази инварианта.
    pub fn add_qualified(&mut self, key: &str, def: ProcedureDef) {
        let key = key.to_lowercase();
        if let Some(existing) = self.map.get(&key) {
            if existing.def.kind == def.kind {
                self.duplicates.push(def.name.clone());
            }
        }
        self.map.insert(key, Procedure { def });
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
