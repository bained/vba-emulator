//! VBA стойности.
//!
//! Целта е да покриваме семантиката на VBA, доколкото е нужно за алгоритмичен
//! код: `Empty`, `Null`, `Nothing`, числа, текст, дата, boolean.
//!
//! Ключови VBA правила, които тук са изрични:
//! - `True` е **-1**, `False` е **0** (не 1/0!).
//! - `Empty + 0 = 0`, `Empty & "x" = "x"`.
//! - `Null` пропагира (всяка аритметика с Null дава Null).

use std::cell::RefCell;
use std::fmt;
use std::rc::Rc;

/// Данни на VBA масив: граници + елементи (ред-мажорно, `items` е плосък).
///
/// VBA масивите могат да са 1D (`Dim a(1 To 10)`) или 2D (`Dim a(1 To 5, 1 To 5)`),
/// с произволна долна граница. Затова пазим границите по размерност.
///
/// За да остане 1D кодът непроменен, **1D масив** е `dims = [(lb, ub), (0, 0)]`,
/// т.е. една колона. `len()` тогава е точно `ub - lb + 1`.
#[derive(Debug, Clone)]
pub struct VbaArrayData {
    /// `(lower, upper)` за всяка размерност. 1D → втората е `(0, 0)`.
    pub dims: [(i64, i64); 2],
    /// Брой използвани размерности (1 или 2).
    pub ndims: u8,
    /// Плосък ред-мажорен вектор с елементите.
    pub items: Vec<VbaValue>,
}

impl Default for VbaArrayData {
    fn default() -> Self {
        VbaArrayData {
            dims: [(0, -1), (0, 0)],
            ndims: 1,
            items: Vec::new(),
        }
    }
}

impl VbaArrayData {
    /// Създава 1D масив с граници `lb..=ub`.
    pub fn with_lb(lb: i64, items: Vec<VbaValue>) -> Self {
        let ub = lb + items.len() as i64 - 1;
        VbaArrayData {
            dims: [(lb, ub), (0, 0)],
            ndims: 1,
            items,
        }
    }

    /// Създава 2D масив с граници `(lb1..=ub1) x (lb2..=ub2)`, запълнен с `Empty`.
    pub fn new_2d(lb1: i64, ub1: i64, lb2: i64, ub2: i64) -> Self {
        let rows = (ub1 - lb1 + 1).max(0) as usize;
        let cols = (ub2 - lb2 + 1).max(0) as usize;
        VbaArrayData {
            dims: [(lb1, ub1), (lb2, ub2)],
            ndims: 2,
            items: vec![VbaValue::Empty; rows * cols],
        }
    }

    /// Долна граница за 1D.
    pub fn lb(&self) -> i64 {
        self.dims[0].0
    }

    /// `UBound` за 1D = lb + len - 1.
    pub fn ubound(&self) -> i64 {
        self.dims[0].1
    }

    /// Брой елементи в първата размерност (`UBound - LBound + 1`).
    pub fn len(&self) -> usize {
        (self.dims[0].1 - self.dims[0].0 + 1).max(0) as usize
    }

    pub fn is_empty(&self) -> bool {
        self.items.is_empty()
    }

    /// Брой колони (1D → 1).
    fn cols(&self) -> usize {
        (self.dims[1].1 - self.dims[1].0 + 1).max(0) as usize
    }

    /// Плосък индекс от VBA-индекси. Връща `None` при out of bounds.
    pub fn flat_index(&self, idx1: i64, idx2: i64) -> Option<usize> {
        let (lb1, ub1) = self.dims[0];
        let (lb2, ub2) = self.dims[1];
        if idx1 < lb1 || idx1 > ub1 || idx2 < lb2 || idx2 > ub2 {
            return None;
        }
        let row = (idx1 - lb1) as usize;
        let col = (idx2 - lb2) as usize;
        Some(row * self.cols() + col)
    }

    /// Взема елемент по 1D VBA-индекс.
    pub fn get(&self, idx: i64) -> Option<&VbaValue> {
        let flat = self.flat_index(idx, self.dims[1].0)?;
        self.items.get(flat)
    }

    /// Взема елемент по 2D VBA-индекси.
    pub fn get2(&self, i: i64, j: i64) -> Option<&VbaValue> {
        let flat = self.flat_index(i, j)?;
        self.items.get(flat)
    }

    /// Задава елемент по 1D VBA-индекс. Връща Err при out of bounds.
    pub fn set(&mut self, idx: i64, value: VbaValue) -> Result<(), ()> {
        let flat = self.flat_index(idx, self.dims[1].0).ok_or(())?;
        self.items[flat] = value;
        Ok(())
    }

    /// Задава елемент по 2D VBA-индекси. Връща Err при out of bounds.
    pub fn set2(&mut self, i: i64, j: i64, value: VbaValue) -> Result<(), ()> {
        let flat = self.flat_index(i, j).ok_or(())?;
        self.items[flat] = value;
        Ok(())
    }

    /// Границите като `((lb1, ub1), (lb2, ub2))` — за `LBound`/`UBound`.
    pub fn bounds(&self, dim: usize) -> Option<(i64, i64)> {
        if dim >= 1 && dim <= self.ndims as usize {
            Some(self.dims[dim - 1])
        } else {
            None
        }
    }
}

/// Масив (VBA `Variant()`/`Long()`...). Споделя се по референция (`Rc<RefCell>`),
/// за да може да се подава в процедури и да се променя (както VBA прави).
pub type VbaArray = Rc<RefCell<VbaArrayData>>;

/// Помощна функция: създава 1D масив с `lb..=ub` граници.
pub fn make_array(lb: i64, ub: i64) -> VbaArray {
    make_array_with(lb, ub, VbaValue::Empty)
}

/// 1D масив, запълнен с `fill`.
///
/// ВАЖНО: VBA запълва масива със **default стойност по тип**, не с `Empty`:
/// `Dim a(1 To 3) As Long` → всички елементи са `0`, `As String` → `""`.
/// `Empty` е само за `Variant`. Измерено в реален Excel.
/// Без това `a(2)` на `Long` масив връщаше `Empty` вместо `0`.
pub fn make_array_with(lb: i64, ub: i64, fill: VbaValue) -> VbaArray {
    let len = (ub - lb + 1).max(0) as usize;
    Rc::new(RefCell::new(VbaArrayData::with_lb(
        lb,
        (0..len).map(|_| fill.clone()).collect(),
    )))
}

/// Помощна функция: създава 2D масив с `(lb1..=ub1) x (lb2..=ub2)`.
pub fn make_array_2d(lb1: i64, ub1: i64, lb2: i64, ub2: i64) -> VbaArray {
    make_array_2d_with(lb1, ub1, lb2, ub2, VbaValue::Empty)
}

/// 2D масив, запълнен с `fill` (виж `make_array_with` защо е нужно).
pub fn make_array_2d_with(lb1: i64, ub1: i64, lb2: i64, ub2: i64, fill: VbaValue) -> VbaArray {
    let rows = (ub1 - lb1 + 1).max(0) as usize;
    let cols = (ub2 - lb2 + 1).max(0) as usize;
    Rc::new(RefCell::new(VbaArrayData {
        dims: [(lb1, ub1), (lb2, ub2)],
        ndims: 2,
        items: vec![fill; rows * cols],
    }))
}

#[derive(Debug, Clone)]
pub enum VbaValue {
    /// Неинициализирана променлива (Dim без присвояване).
    Empty,
    /// Null (от база данни / Variant).
    Null,
    /// Обектна референция без стойност.
    Nothing,
    /// Цяло число (VBA Integer/Long — тук ги обединяваме в i64).
    Int(i64),
    /// Число с плаваща точка (VBA Double/Single).
    Float(f64),
    /// Дата/време (VBA `Date` = `Double` с OLE Automation serial).
    /// Цялата част = дни от 1899-12-30, дробната = част от денонощието.
    Date(f64),
    /// Низ (String).
    Str(String),
    /// Булево. ВАЖНО: VBA `True` се държи като -1 при аритметика.
    Bool(bool),
    /// Обект (Range, Worksheet...), регистриран в `objects`.
    Object(usize),
    /// Масив (VBA Variant()). Споделен чрез `Rc<RefCell>`.
    Array(VbaArray),
}

impl VbaValue {
    /// Стойността като число (за аритметика / coercion).
    /// Връща None за Null/Nothing/Object.
    ///
    /// ## Десетичен разделител (запетая vs точка)
    ///
    /// VBA е **локално-зависим**: в BG/DE локал `"1,5"` е 1.5, в EN локал
    /// `"1.5"` е 1.5. Затова приемаме и двете:
    ///
    /// | Вход | Резултат | Защо |
    /// |---|---|---|
    /// | `"1.5"` | 1.5 | стандартен float |
    /// | `"1,5"` | **1.5** | само една запетая → десетична |
    /// | `"1.234,56"` | **1234.56** | запетая + точка → запетая е десетична |
    /// | `"1,234.56"` | **1234.56** | обратно (EN стил) |
    /// | `"1,234"` | **1.234** ⚠️ | само запетая → десетична (BG локал) |
    ///
    /// ⚠️ **Известно ограничение:** `"1,234"` в EN локал значи 1234, но ние
    /// го четем като 1.234. Изборът е умишлен: BG/DE локал е по-вероятен в
    /// нашия контекст, а `"1,234"` за „хиляда" е рядко в CSV с кавички
    /// (`Write #` го записва като `1234`, без запетая).
    ///
    /// **Реален случай:** `convertDotToComma` в modFunctions.bas прави
    /// `CDbl(Replace("1.5", ".", ","))` → `CDbl("1,5")` и това гърмеше.
    pub fn as_number(&self) -> Option<f64> {
        match self {
            VbaValue::Empty => Some(0.0),
            VbaValue::Int(i) => Some(*i as f64),
            VbaValue::Float(f) => Some(*f),
            VbaValue::Date(d) => Some(*d),
            VbaValue::Bool(b) => Some(if *b { -1.0 } else { 0.0 }), // VBA: True = -1
            VbaValue::Str(s) => parse_local_number(s),
            _ => None,
        }
    }

    /// Ако стойността е дата — серийният ѝ номер (или дата от текст).
    pub fn as_date_serial(&self) -> Option<f64> {
        match self {
            VbaValue::Date(d) => Some(*d),
            VbaValue::Str(s) => crate::date::parse_date_str(s),
            VbaValue::Int(i) => Some(*i as f64),
            VbaValue::Float(f) => Some(*f),
            _ => None,
        }
    }

    /// Стойността като цяло число.
    pub fn as_int(&self) -> Option<i64> {
        self.as_number().map(|n| n as i64)
    }

    /// Стойността като низ (VBA `CStr`-подобна coercion).
    pub fn as_string(&self) -> String {
        match self {
            VbaValue::Empty => String::new(),
            VbaValue::Null => "Null".to_string(),
            VbaValue::Nothing => "Nothing".to_string(),
            VbaValue::Int(i) => i.to_string(),
            VbaValue::Float(f) => {
                // Ако е цяло число, печатаме без `.0` — като VBA. НО само ако
                // се побира в i64: `1e20 as i64` satur-ва до i64::MAX и
                // печата 9223372036854775807 вместо 1E+20. Виж
                // `docs/ai/_FIXED.md` BUG 19.
                const I64_LO: f64 = -9_223_372_036_854_775_808.0;
                const I64_HI: f64 = 9_223_372_036_854_775_807.0;
                if f.fract() == 0.0 && *f >= I64_LO && *f <= I64_HI {
                    format!("{}", *f as i64)
                } else {
                    format!("{}", f)
                }
            }
            VbaValue::Str(s) => s.clone(),
            VbaValue::Date(d) => crate::date::display_from_serial(*d),
            VbaValue::Bool(b) => if *b { "True" } else { "False" }.to_string(),
            VbaValue::Object(id) => format!("<object#{}>", id),
            VbaValue::Array(arr) => {
                // VBA Variant() → "(a=1, b=2)" в debug; тук кратко: "[1, 2, 3]"
                let nums: Vec<String> = arr.borrow().items.iter().map(|v| v.as_string()).collect();
                format!("[{}]", nums.join(", "))
            }
        }
    }

    /// VBA truthiness: `0`, `Empty`, `""` са False; останалото е True.
    /// `Null` не е нито True, нито False → тук рутираме към false за простота.
    pub fn as_bool(&self) -> bool {
        match self {
            VbaValue::Empty => false,
            VbaValue::Null => false,
            VbaValue::Nothing => false,
            VbaValue::Int(i) => *i != 0,
            VbaValue::Float(f) => *f != 0.0,
            VbaValue::Date(d) => *d != 0.0,
            VbaValue::Str(s) => !s.is_empty(),
            VbaValue::Bool(b) => *b,
            VbaValue::Object(_) => true,
            VbaValue::Array(arr) => !arr.borrow().items.is_empty(),
        }
    }

    pub fn type_name(&self) -> &'static str {
        match self {
            VbaValue::Empty => "Empty",
            VbaValue::Null => "Null",
            VbaValue::Nothing => "Nothing",
            VbaValue::Int(_) => "Long",
            VbaValue::Float(_) => "Double",
            VbaValue::Date(_) => "Date",
            VbaValue::Str(_) => "String",
            VbaValue::Bool(_) => "Boolean",
            VbaValue::Object(_) => "Object",
            VbaValue::Array(_) => "Variant()",
        }
    }

    /// Привежда стойност към `Single` точност, ако променливата е
    /// декларирана `As Single`.
    ///
    /// ## Защо това е „минималният вариант“ на `Single`
    ///
    /// Емулаторът има **един** тип за дробни числа (`Float(f64)`), а не
    /// отделен `Single(f32)`. Пълният вариант (нов вариант на `VbaValue`)
    /// би изисквал ~16 нови `match`-арма и преглед на 16 `catch-all`
    /// (`_ => None`), които иначе биха глътнали `Single` тихо.
    ///
    /// Затова тук правим само **закръглянето до `f32`**, което е
    /// единствената наблюдаема разлика в стойностите:
    ///
    /// ```text
    /// Dim s As Single : s = 0.1
    /// s * 3  →  0.3          (VBA/Excel, защото 0.1 е закръглено до f32)
    /// ```
    ///
    /// без това `s * 3` дава `0.30000000000000004` (точността на `f64`).
    ///
    /// **Какво НЕ прави:** не сменя варианта на стойността, значи
    /// `TypeName`/`VarType` на **израз** остават `"Double"`/5. За
    /// променлива те се коригират отделно в `Interp::invoke` (вижда името).
    /// Това дори е по-точно: в Excel `s * 2` също е `Double`.
    ///
    /// ⚠️ Прилага се само за `Float`. `Int(1)` в `Dim s As Single` става
    /// `Float(1.0)` в `init_decl_value`, така че обхватът е пълен.
    pub fn as_single_precision(self) -> VbaValue {
        match self {
            VbaValue::Float(f) => VbaValue::Float(f as f32 as f64),
            other => other,
        }
    }
    /// Форматира число като `Single` — **7 значещи цифри**, както VBA.
    ///
    /// ## Защо е нужно отделно от `as_string`
    ///
    /// `Float(f32 as f64)` съдържа пълния `f64` боклук от разширяването:
    ///
    /// ```text
    /// s = 0.1        ' съхранено като f32
    /// as_string()  →  "0.10000000149011612"   ← f64 точност
    /// as_single()  →  "0.1"                   ← VBA печата това
    /// ```
    ///
    /// VBA печата `Single` с **7 значещи цифри** (32-битов float има ~7.2
    /// десетични цифри). Затова `Debug.Print s` в Excel показва `0.1`, а не
    /// вътрешното `0.10000000149011612`.
    ///
    /// Ако интерпретаторът знае, че променливата е `As Single`, ползва тази
    /// функция; иначе `as_string` (f64).
    pub fn as_single_string(&self) -> Option<String> {
        match self {
            VbaValue::Float(f) => {
                // `{:.7}` = 7 значещи цифри след водещата → близко до VBA.
                // Първо минаваме през f32, за да е същата стойност.
                let v = *f as f32;
                if v.fract() == 0.0 && v.abs() < 1e15 {
                    return Some(format!("{}", v as i64));
                }
                let s = format!("{}", v);
                // Rust печата най-краткото точно представяне на f32 —
                // за 0.1f32 това е "0.1". Ако все пак излезе дълъг низ
                // (напр. от изчисление), ограничаваме до 7 значещи цифри.
                if s.len() <= 12 {
                    Some(s)
                } else {
                    Some(format!("{:.7}", v))
                }
            }
            _ => None,
        }
    }

    ///
    /// `TypeName(CSng(1.5))` е `"Double"` (вж. `builtins/math/csng.md`), но
    /// `Dim s As Single : TypeName(s)` трябва да е `"Single"` — Excel гледа
    /// декларирания тип, не стойността. Затова когато интерпретаторът знае
    /// името (`var_types`), той подменя отговора.
    pub fn type_name_as_declared(&self, declared: &str) -> &'static str {
        if declared.eq_ignore_ascii_case("single") {
            // `Single` е числов тип: само числовите стойности стават
            // `"Single"`. `Null`/`Empty` си остават такива.
            match self {
                VbaValue::Int(_) | VbaValue::Float(_) => return "Single",
                _ => {}
            }
        }
        self.type_name()
    }
}

/// Парсва число с **локален** десетичен разделител (запетая ИЛИ точка).
///
/// Виж [`VbaValue::as_number`] за пълната таблица на случаите.
///
/// Правилото е опростено, но покрива реалния код:
/// * само точка (`"1.5"`) → стандартен float;
/// * **и** точка, **и** запетая (`"1.234,56"` / `"1,234.56"`) → последната
///   от двете е десетична, другата е разделител за хиляди;
/// * **само** запетая (`"1,5"`) → десетична (BG/DE локал);
/// * иначе → `parse::<f64>()` (за прости случаи).
fn parse_local_number(s: &str) -> Option<f64> {
    let t = s.trim();
    if t.is_empty() {
        return None;
    }
    let has_dot = t.contains('.');
    let has_comma = t.contains(',');
    let cleaned: String = match (has_dot, has_comma) {
        // И двете → последната е десетична, другата махаме.
        (true, true) => {
            let last_dot = t.rfind('.').unwrap_or(0);
            let last_comma = t.rfind(',').unwrap_or(0);
            if last_comma > last_dot {
                // "1.234,56" → "1234.56"
                t.replace('.', "").replace(',', ".")
            } else {
                // "1,234.56" → "1234.56"
                t.replace(',', "")
            }
        }
        // Само запетая → десетична.
        (false, true) => t.replace(',', "."),
        // Само точка или нищо — както е.
        _ => t.to_string(),
    };
    cleaned.parse::<f64>().ok()
}

impl PartialEq for VbaValue {
    fn eq(&self, other: &Self) -> bool {
        use VbaValue::*;
        match (self, other) {
            (Empty, Empty) => true,
            (Null, Null) => true,
            (Nothing, Nothing) => true,
            (Int(a), Int(b)) => a == b,
            (Float(a), Float(b)) => a == b,
            (Date(a), Date(b)) => a == b,
            (Str(a), Str(b)) => a == b,
            (Bool(a), Bool(b)) => a == b,
            (Object(a), Object(b)) => a == b,
            (Array(a), Array(b)) => {
                let a = a.borrow();
                let b = b.borrow();
                if a.ndims != b.ndims || a.dims != b.dims || a.items.len() != b.items.len() {
                    return false;
                }
                a.items.iter().zip(b.items.iter()).all(|(x, y)| x == y)
            }
            _ => false,
        }
    }
}

impl fmt::Display for VbaValue {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(f, "{}", self.as_string())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn true_is_minus_one() {
        assert_eq!(VbaValue::Bool(true).as_number(), Some(-1.0));
        assert_eq!(VbaValue::Bool(false).as_number(), Some(0.0));
    }

    #[test]
    fn empty_numeric_is_zero() {
        assert_eq!(VbaValue::Empty.as_number(), Some(0.0));
    }

    #[test]
    fn string_to_number() {
        assert_eq!(VbaValue::Str("  42 ".into()).as_number(), Some(42.0));
        assert_eq!(VbaValue::Str("abc".into()).as_number(), None);
    }

    // --- Локален десетичен разделител (реален код: convertDotToComma) ------

    /// **Реален случай (modFunctions.bas, `convertDotToComma`):**
    /// `CDbl(Replace("1.5", ".", ","))` → `CDbl("1,5")` гърмеше, защото
    /// `"1,5".parse::<f64>()` не работи в Rust.
    #[test]
    fn comma_decimal_separator_is_accepted() {
        assert_eq!(VbaValue::Str("1,5".into()).as_number(), Some(1.5));
        assert_eq!(VbaValue::Str("2,75".into()).as_number(), Some(2.75));
        assert_eq!(VbaValue::Str("-0,25".into()).as_number(), Some(-0.25));
    }

    #[test]
    fn dot_decimal_separator_still_works() {
        assert_eq!(VbaValue::Str("1.5".into()).as_number(), Some(1.5));
    }

    /// И двете → последната е десетична, другата е разделител за хиляди.
    #[test]
    fn both_separators_last_one_is_decimal() {
        // BG стил: 1.234,56
        assert_eq!(VbaValue::Str("1.234,56".into()).as_number(), Some(1234.56));
        // EN стил: 1,234.56
        assert_eq!(VbaValue::Str("1,234.56".into()).as_number(), Some(1234.56));
    }

    /// Документирано ограничение: `"1,234"` (само запетая) се чете като 1.234,
    /// не като 1234. Това е умишлен избор в полза на BG/DE локал.
    #[test]
    fn comma_only_is_decimal_documented_limitation() {
        assert_eq!(VbaValue::Str("1,234".into()).as_number(), Some(1.234));
    }

    #[test]
    fn array_1d_has_single_column() {
        let d = VbaArrayData::with_lb(1, vec![VbaValue::Int(7), VbaValue::Int(8)]);
        assert_eq!(d.ndims, 1);
        assert_eq!(d.lb(), 1);
        assert_eq!(d.ubound(), 2);
        assert_eq!(d.len(), 2);
        assert_eq!(d.dims[1], (0, 0));
        assert!(matches!(d.get(2), Some(VbaValue::Int(8))));
        assert!(d.get(3).is_none());
    }

    #[test]
    fn array_2d_row_major_layout() {
        let mut d = VbaArrayData::new_2d(1, 2, 1, 3);
        assert_eq!(d.ndims, 2);
        assert_eq!(d.items.len(), 6);
        d.set2(1, 3, VbaValue::Int(13)).unwrap();
        // ред 0, колона 2 → плосък индекс 2
        assert_eq!(d.flat_index(1, 3), Some(2));
        assert_eq!(
            d.items[2],
            VbaValue::Int(13),
            "row-major: (1,3) must be index 2"
        );
        d.set2(2, 1, VbaValue::Int(21)).unwrap();
        assert_eq!(d.flat_index(2, 1), Some(3));
        assert!(d.get2(1, 4).is_none(), "column out of bounds");
        assert!(d.get2(3, 1).is_none(), "row out of bounds");
    }

    #[test]
    fn array_2d_bounds_query() {
        let d = VbaArrayData::new_2d(1, 5, 2, 4);
        assert_eq!(d.bounds(1), Some((1, 5)));
        assert_eq!(d.bounds(2), Some((2, 4)));
        assert_eq!(d.bounds(3), None);
        assert_eq!(d.bounds(0), None);
    }
}
