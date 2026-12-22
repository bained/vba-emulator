//! Данни на Excel workbook: листове и клетки.
//!
//! Стойностите на клетките са `VbaValue`, за да се вържат директно към
//! интерпретатора: число → `Float`, текст → `Str`, boolean → `Bool`,
//! празна клетка → `Empty`, грешка (`#N/A`) → `Str("#N/A")`.

use std::collections::HashMap;

use crate::value::VbaValue;

/// Една клетка.
#[derive(Debug, Clone, Default)]
pub struct Cell {
    /// Стойност (изчислена/записана).
    pub value: Option<VbaValue>,
    /// Формула (ако клетката е формула) — само за четене, не се пресмята.
    pub formula: Option<String>,
    /// `true`, когато формулата е **зависима от променена клетка** и
    /// кешираната стойност (`value`) вече НЕ е вярна.
    ///
    /// Защо е нужно: `.xlsx` пази `<f>SUM(B1:B2)</f><v>45.5</v>` — `<v>` е
    /// **кешираното** изчисление на Excel при последното записване. Ако след
    /// `load_workbook` кодът направи `Range("B1").Value = 100`, кешът става
    /// невалиден. Връщането на старото `45.5` би било **тихо грешен резултат**.
    /// Затова маркираме и `read_range_value` връща `Empty` (видимо).
    pub cached_is_stale: bool,
}

impl Cell {
    /// Клетка със стойност (без формула).
    pub fn with_value(v: VbaValue) -> Self {
        Cell {
            value: Some(v),
            formula: None,
            cached_is_stale: false,
        }
    }

    /// VBA `.Value` / `.Value2` — `Empty`, ако клетката е празна
    /// **или** кешираната стойност на формулата е остаряла.
    pub fn vba_value(&self) -> VbaValue {
        if self.cached_is_stale {
            // Кешът е невалиден — не връщаме старо число (тиха грешка).
            return VbaValue::Empty;
        }
        self.value.clone().unwrap_or(VbaValue::Empty)
    }

    /// VBA `.Text` — каквото вижда потребителят.
    ///
    /// За остаряла формула показва `#STALE!` (нарочно видимо, не празно —
    /// за да се хване веднага в `Debug.Print`).
    pub fn display(&self) -> String {
        if self.cached_is_stale {
            return "#STALE!".to_string();
        }
        if let Some(v) = &self.value {
            v.as_string()
        } else if let Some(f) = &self.formula {
            f.clone()
        } else {
            String::new()
        }
    }

    /// `true`, ако клетката е формула.
    pub fn is_formula(&self) -> bool {
        self.formula.is_some()
    }
}

/// Един лист: име + клетки по адрес (`"A1"`).
#[derive(Debug, Clone, Default)]
pub struct Worksheet {
    pub name: String,
    /// Максимален използван ред/колона (1-based); 0 = празен лист.
    pub max_row: i64,
    pub max_col: i64,
    cells: HashMap<String, Cell>,
}

impl Worksheet {
    pub fn new(name: &str) -> Self {
        Worksheet {
            name: name.to_string(),
            max_row: 0,
            max_col: 0,
            cells: HashMap::new(),
        }
    }

    /// Задава клетка по адрес (`"B3"`). Обновява `max_row`/`max_col`.
    pub fn set_cell(&mut self, addr: &str, cell: Cell) {
        if let Some((r, c)) = parse_addr(addr) {
            if r > self.max_row {
                self.max_row = r;
            }
            if c > self.max_col {
                self.max_col = c;
            }
        }
        self.cells.insert(addr.to_uppercase(), cell);
    }

    /// Клетка по адрес (или празна).
    pub fn get_cell(&self, addr: &str) -> Cell {
        self.cells
            .get(&addr.to_uppercase())
            .cloned()
            .unwrap_or_default()
    }

    pub fn is_empty(&self) -> bool {
        self.cells.is_empty()
    }

    /// Маркира като остарели всички формули, които **реферират** `changed_addr`.
    ///
    /// Извиква се след всеки запис в клетка. Така `.Value` на зависима
    /// формула няма да върне старото кеширано число (тиха грешка).
    ///
    /// Поддържа референциите, които реалният Excel код ползва:
    /// `B1`, `$B$1`, `B1:C5`, `Sheet2!B1` (листът се игнорира — сверяваме
    /// само в текущия лист, което е консервативно: маркира повече, не по-малко).
    pub fn invalidate_formulas_depending_on(&mut self, changed_addr: &str) {
        let Some((row, col)) = parse_addr(changed_addr) else {
            return;
        };
        let mut targets: Vec<String> = Vec::new();
        for (addr, cell) in self.cells.iter() {
            let Some(f) = &cell.formula else { continue };
            if formula_references(f, row, col) {
                targets.push(addr.clone());
            }
        }
        for addr in targets {
            if let Some(cell) = self.cells.get_mut(&addr) {
                cell.cached_is_stale = true;
            }
        }
    }

    /// Всички адреси на клетки, които са формули.
    pub fn formula_addresses(&self) -> Vec<String> {
        self.cells
            .iter()
            .filter(|(_, c)| c.is_formula())
            .map(|(a, _)| a.clone())
            .collect()
    }

    /// Маркира **всички** формули като остарели (напр. след `Calculate` —
    /// емулаторът не може да ги сметне, затова не лъжем с кеша).
    pub fn invalidate_all_formulas(&mut self) {
        for cell in self.cells.values_mut() {
            if cell.formula.is_some() {
                cell.cached_is_stale = true;
            }
        }
    }
}

/// Референцира ли формулата клетка `(target_row, target_col)`?
///
/// Разпознава `B1`, `$B$1`, диапазони `B1:C5`, `Sheet!B1`.
/// **Консервативно:** при съмнение казва `true` (маркира повече).
fn formula_references(formula: &str, target_row: i64, target_col: i64) -> bool {
    let bytes: Vec<char> = formula.chars().collect();
    let mut i = 0usize;
    while i < bytes.len() {
        // Изходна точка: буква (не част от идентификатор преди нея)
        let is_word_start = bytes[i].is_ascii_alphabetic()
            && (i == 0
                || !(bytes[i - 1].is_ascii_alphanumeric()
                    || bytes[i - 1] == '_'
                    || bytes[i - 1] == '.')); // `Foo.B1` не е клетка след точка
        if !is_word_start {
            i += 1;
            continue;
        }
        // Четем `[$]COL[$]ROW`
        let start = i;
        let mut j = i;
        let mut col_str = String::new();
        if j < bytes.len() && bytes[j] == '$' {
            j += 1;
        }
        while j < bytes.len() && bytes[j].is_ascii_alphabetic() && col_str.len() < 3 {
            col_str.push(bytes[j].to_ascii_uppercase());
            j += 1;
        }
        if j < bytes.len() && bytes[j] == '$' {
            j += 1;
        }
        let mut row_str = String::new();
        while j < bytes.len() && bytes[j].is_ascii_digit() && row_str.len() < 7 {
            row_str.push(bytes[j]);
            j += 1;
        }
        if col_str.is_empty() || row_str.is_empty() {
            // Не е клетка — продължаваме след началото.
            i = start + 1;
            continue;
        }
        // След числото не бива да има буква/цифра (`SUM1` не е клетка).
        let after_ok = j >= bytes.len() || !(bytes[j].is_ascii_alphanumeric() || bytes[j] == '_');
        if !after_ok {
            i = start + 1;
            continue;
        }
        let col = col_letters_to_num(&col_str);
        let row: i64 = row_str.parse().unwrap_or(0);
        if col == target_col && row == target_row {
            return true;
        }
        // Диапазон `B1:C5` — проверяваме и втората част.
        if j < bytes.len() && bytes[j] == ':' {
            let mut k = j + 1;
            if k < bytes.len() && bytes[k] == '$' {
                k += 1;
            }
            let mut col2 = String::new();
            while k < bytes.len() && bytes[k].is_ascii_alphabetic() && col2.len() < 3 {
                col2.push(bytes[k].to_ascii_uppercase());
                k += 1;
            }
            if k < bytes.len() && bytes[k] == '$' {
                k += 1;
            }
            let mut row2 = String::new();
            while k < bytes.len() && bytes[k].is_ascii_digit() && row2.len() < 7 {
                row2.push(bytes[k]);
                k += 1;
            }
            if !col2.is_empty() && !row2.is_empty() {
                let c2 = col_letters_to_num(&col2);
                let r2: i64 = row2.parse().unwrap_or(0);
                let (rlo, rhi) = if row <= r2 { (row, r2) } else { (r2, row) };
                let (clo, chi) = if col <= c2 { (col, c2) } else { (c2, col) };
                if (rlo..=rhi).contains(&target_row) && (clo..=chi).contains(&target_col) {
                    return true;
                }
                i = k;
                continue;
            }
        }
        i = j.max(start + 1);
    }
    false
}

/// `"B"` → 2, `"AA"` → 27.
fn col_letters_to_num(s: &str) -> i64 {
    let mut col = 0i64;
    for c in s.chars() {
        col = col * 26 + (c as i64 - 'A' as i64 + 1);
    }
    col
}

/// Целият workbook.
#[derive(Debug, Clone, Default)]
pub struct Workbook {
    pub sheets: Vec<Worksheet>,
}

impl Workbook {
    /// Лист по име (без значение от главни/малки букви).
    pub fn sheet(&self, name: &str) -> Option<&Worksheet> {
        self.sheets
            .iter()
            .find(|s| s.name.eq_ignore_ascii_case(name))
    }

    /// Лист по 1-based индекс.
    pub fn sheet_by_index(&self, index: i64) -> Option<&Worksheet> {
        if index < 1 {
            return None;
        }
        self.sheets.get((index - 1) as usize)
    }

    /// Лист по име (mut).
    pub fn sheet_mut(&mut self, name: &str) -> Option<&mut Worksheet> {
        self.sheets
            .iter_mut()
            .find(|s| s.name.eq_ignore_ascii_case(name))
    }
}

// ---------------------------------------------------------------------------
// Адреси на клетки: "A1" ↔ (ред, колона)
// ---------------------------------------------------------------------------

/// `"B3"` → `(3, 2)`. Връща `None` за невалиден адрес.
pub fn parse_addr(addr: &str) -> Option<(i64, i64)> {
    let addr = addr.trim();
    let mut col: i64 = 0;
    let mut idx = 0;
    let bytes = addr.as_bytes();
    while idx < bytes.len() && bytes[idx].is_ascii_alphabetic() {
        let c = bytes[idx].to_ascii_uppercase();
        col = col * 26 + (c - b'A' + 1) as i64;
        idx += 1;
    }
    if idx == 0 || idx >= bytes.len() {
        return None;
    }
    let row: i64 = addr[idx..].parse().ok()?;
    if col < 1 || row < 1 {
        return None;
    }
    Some((row, col))
}

/// `(3, 2)` → `"B3"`.
pub fn make_addr(row: i64, col: i64) -> String {
    let mut c = col.max(1);
    let mut letters = Vec::new();
    while c > 0 {
        let rem = ((c - 1) % 26) as u8;
        letters.push((b'A' + rem) as char);
        c = (c - 1) / 26;
    }
    letters.reverse();
    format!("{}{}", letters.into_iter().collect::<String>(), row.max(1))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn parse_simple_address() {
        assert_eq!(parse_addr("A1"), Some((1, 1)));
        assert_eq!(parse_addr("B3"), Some((3, 2)));
        assert_eq!(parse_addr("Z1"), Some((1, 26)));
        assert_eq!(parse_addr("AA1"), Some((1, 27)));
        assert_eq!(parse_addr("AB100"), Some((100, 28)));
        assert_eq!(parse_addr("a1"), Some((1, 1)));
    }

    #[test]
    fn parse_invalid_address() {
        assert_eq!(parse_addr(""), None);
        assert_eq!(parse_addr("1"), None);
        assert_eq!(parse_addr("A"), None);
        assert_eq!(parse_addr("A0"), None);
    }

    #[test]
    fn make_address_roundtrip() {
        for (r, c) in [(1, 1), (3, 2), (100, 28), (10, 702)] {
            let a = make_addr(r, c);
            assert_eq!(parse_addr(&a), Some((r, c)), "addr {}", a);
        }
        assert_eq!(make_addr(1, 1), "A1");
        assert_eq!(make_addr(3, 2), "B3");
        assert_eq!(make_addr(1, 27), "AA1");
    }

    #[test]
    fn worksheet_tracks_max() {
        let mut ws = Worksheet::new("Sheet1");
        ws.set_cell("B3", Cell::default());
        assert_eq!((ws.max_row, ws.max_col), (3, 2));
        ws.set_cell("A1", Cell::default());
        assert_eq!((ws.max_row, ws.max_col), (3, 2));
        ws.set_cell("J2", Cell::default());
        assert_eq!((ws.max_row, ws.max_col), (3, 10));
    }
}
