//! Регистър на обектите (Excel обектен модел).
//!
//! **Цел:** интерпретаторът да НЕ знае какво е `Range` или `Cells`. Той само
//! пита регистъра: "Това име обект ли е? Ако да — върни обект, ако ли не —
//! върни грешка".
//!
//! **Разширяване:** добавяш нов обект/глобал с ЕДИН ред в `GLOBALS`.
//!
//! Засега покриваме само минимума за алгоритмичен код:
//! - `Debug.Print` (не е обект, а statement — виж `interp`)
//! - `Range("A1")`, `Cells(r, c)`, `ActiveCell`, `ActiveSheet`
//! - `Worksheet`/`Workbook` — засегнати като плейсхолдъри.
//!
//! Как да добавяш свойство: `Property` enum + `get_property` match. Само това.

use std::collections::HashMap;
use std::sync::OnceLock;

/// Един обект има тип + речник от свойства (стойности).
/// За по-сложни обекти в бъдеще — може да се наследява.
/// Какво точно представлява Excel-обект в интерпретатора.
///
/// Живее в `VbaObject`, за да може интерпретаторът да намери клетката при
/// `.Value` / `.Value = x`, без да дублира данни.
#[derive(Debug, Clone, PartialEq)]
pub enum ExcelRef {
    /// Лист от workbook `book` с име `sheet`.
    Worksheet { book: usize, sheet: String },
    /// Диапазон/клетка от лист: `book`, `sheet`, адрес `A1` или `A1:C5`.
    Range {
        book: usize,
        sheet: String,
        address: String,
    },
}

#[derive(Debug, Clone)]
pub struct VbaObject {
    pub type_name: String,
    pub props: HashMap<String, crate::value::VbaValue>,
    /// За потребителски клас: име на класа (напр. `clsCounter`). `None` за
    /// вградените обекти (Dictionary, Range...).
    pub class_name: Option<String>,
    /// Ако е Excel обект (Worksheet/Range) — къде сочи.
    pub excel: Option<ExcelRef>,
    /// За Dictionary: подредени (key, value) двойки.
    pub dict_entries: Option<Vec<(crate::value::VbaValue, crate::value::VbaValue)>>,
    /// За Collection: подредени (item, key).
    pub collection_entries: Option<Vec<CollectionEntry>>,
    /// За UDT instance (`Dim p As Point`): името на типа (`Point`).
    /// `None` за всичко друго.
    pub udt_name: Option<String>,
}

/// Елемент на `VBA.Collection`: стойност + опционален низов ключ.
#[derive(Debug, Clone)]
pub struct CollectionEntry {
    pub item: crate::value::VbaValue,
    pub key: Option<String>,
}

impl VbaObject {
    pub fn new(type_name: &str) -> Self {
        VbaObject {
            type_name: type_name.to_string(),
            props: HashMap::new(),
            class_name: None,
            excel: None,
            dict_entries: None,
            collection_entries: None,
            udt_name: None,
        }
    }

    /// Excel обект (Worksheet или Range) — виж `ExcelRef`.
    pub fn new_excel(type_name: &str, excel_ref: ExcelRef) -> Self {
        let mut o = VbaObject::new(type_name);
        o.excel = Some(excel_ref);
        o
    }

    /// Създава инстанция на потребителски клас (напр. `New clsCounter`).
    pub fn new_class(class_name: &str) -> Self {
        VbaObject {
            type_name: class_name.to_string(),
            props: HashMap::new(),
            class_name: Some(class_name.to_string()),
            excel: None,
            dict_entries: None,
            collection_entries: None,
            udt_name: None,
        }
    }

    /// Създава нов `Scripting.Dictionary`.
    pub fn new_dictionary() -> Self {
        VbaObject {
            type_name: "Dictionary".to_string(),
            props: HashMap::new(),
            class_name: None,
            excel: None,
            dict_entries: Some(Vec::new()),
            collection_entries: None,
            udt_name: None,
        }
    }

    /// Създава нов `VBA.Collection`.
    pub fn new_collection() -> Self {
        VbaObject {
            type_name: "Collection".to_string(),
            props: HashMap::new(),
            class_name: None,
            excel: None,
            dict_entries: None,
            collection_entries: Some(Vec::new()),
            udt_name: None,
        }
    }

    /// Създава инстанция на UDT (`Type Point ...`).
    ///
    /// Полетата се подават като `(име, стойност по подразбиране)`. UDT
    /// instance е `VbaObject`, затова `p.x = 5` / `x = p.x` работят през
    /// нормалния member път без специален код.
    pub fn new_udt(type_name: &str, fields: Vec<(String, crate::value::VbaValue)>) -> Self {
        let mut o = VbaObject::new(type_name);
        for (fname, v) in fields {
            o.set(&fname, v);
        }
        o.udt_name = Some(type_name.to_string());
        o
    }

    /// Създава `VBScript.RegExp` (или `GlobalRegexp`).
    ///
    /// Свойствата (`Pattern`, `Global`, `IgnoreCase`, `MultiLine`) живеят в
    /// `props` и се задават с `.Pattern = "…"` (Property Let); методите
    /// (`Test`, `Execute`, `Replace`) се обработват в `interp::regexp_call`.
    pub fn new_regexp(global_default: bool) -> Self {
        let mut o = VbaObject::new("RegExp");
        o.set("pattern", crate::value::VbaValue::Str(String::new()));
        o.set("global", crate::value::VbaValue::Bool(global_default));
        o.set("ignorecase", crate::value::VbaValue::Bool(false));
        o.set("multiline", crate::value::VbaValue::Bool(false));
        o
    }

    pub fn set(&mut self, name: &str, value: crate::value::VbaValue) {
        self.props.insert(name.to_lowercase(), value);
    }

    pub fn get(&self, name: &str) -> Option<&crate::value::VbaValue> {
        self.props.get(&name.to_lowercase())
    }
}

/// Функция, която създава глобален обект по име.
pub type ObjectFactory = fn() -> VbaObject;

/// Глобални обекти, които съществуват без извикване.
/// Добавяш ред и обектът е достъпен като променлива.
pub const GLOBALS: &[(&str, ObjectFactory)] = &[
    ("activecell", || VbaObject::new("Range")),
    ("activesheet", || VbaObject::new("Worksheet")),
    ("activeworkbook", || VbaObject::new("Workbook")),
];

/// Кеширана карта.
fn global_table() -> &'static HashMap<&'static str, ObjectFactory> {
    static T: OnceLock<HashMap<&'static str, ObjectFactory>> = OnceLock::new();
    T.get_or_init(|| {
        let mut m = HashMap::new();
        for (name, f) in GLOBALS {
            m.insert(*name, *f);
        }
        m
    })
}

pub fn lookup_global(name: &str) -> Option<ObjectFactory> {
    global_table().get(name.to_lowercase().as_str()).copied()
}

/// Фабрики за обекти, които се създават чрез извикване (`Range("A1")`).
/// Форматът е: име-функция → (args) → обект.
pub type ObjectCtor = fn(&[crate::value::VbaValue]) -> crate::error::VbaResult<VbaObject>;

pub const CONSTRUCTORS: &[(&str, ObjectCtor)] = &[("range", ctor_range), ("cells", ctor_cells)];

fn ctor_table() -> &'static HashMap<&'static str, ObjectCtor> {
    static T: OnceLock<HashMap<&'static str, ObjectCtor>> = OnceLock::new();
    T.get_or_init(|| {
        let mut m = HashMap::new();
        for (name, f) in CONSTRUCTORS {
            m.insert(*name, *f);
        }
        m
    })
}

pub fn lookup_ctor(name: &str) -> Option<ObjectCtor> {
    ctor_table().get(name.to_lowercase().as_str()).copied()
}

// ---------------------------------------------------------------------------
// `CreateObject("ProgID")` — регистър на COM-обекти, които емулаторът знае.
// ---------------------------------------------------------------------------
//
// **Разширяване:** добавяш нов `pub fn new_xyz()` и ред `("prog.id", new_xyz)`.
// Реалните COM обекти на Windows се ползват от VBA, но емулаторът им дава
// „чиста“ реализация на разполагане, за да работят еднакво на CI/Linux/Windows.

/// Функция, която създава обект по ProgID.
pub type ComFactory = fn() -> VbaObject;

pub const COM_OBJECTS: &[(&str, ComFactory)] = &[
    ("scripting.dictionary", || VbaObject::new_dictionary()),
    ("vba.collection", || VbaObject::new_collection()),
    ("collection", || VbaObject::new_collection()),
    ("vbscript.regexp", || VbaObject::new_regexp(false)),
    ("vbscript.globalregexp", || VbaObject::new_regexp(true)),
];

/// Създава COM обект по ProgID (lowercase). `None`, ако не е познат.
pub fn create_com_object(prog_id: &str) -> Option<VbaObject> {
    COM_OBJECTS
        .iter()
        .find(|(name, _)| *name == prog_id)
        .map(|(_, f)| f())
}

fn ctor_range(args: &[crate::value::VbaValue]) -> crate::error::VbaResult<VbaObject> {
    let addr = args
        .first()
        .map(|v| v.as_string())
        .ok_or_else(|| crate::error::VbaError::runtime("Range: missing address"))?;
    let mut o = VbaObject::new("Range");
    o.set("address", crate::value::VbaValue::Str(addr));
    o.set("value", crate::value::VbaValue::Empty);
    Ok(o)
}

fn ctor_cells(args: &[crate::value::VbaValue]) -> crate::error::VbaResult<VbaObject> {
    if args.len() < 2 {
        return Err(crate::error::VbaError::runtime(
            "Cells: row and column required",
        ));
    }
    let row = args[0].as_int().unwrap_or(0);
    let col = args[1].as_int().unwrap_or(0);
    let mut o = VbaObject::new("Range");
    // Адресът е A1 формат ("B3"), НЕ R1C1. `make_addr` прави точно това.
    //
    // Реален бъг: `fnColumnToLetter` в modFunctions.bas прави
    //   Split(Cells(1, n).Address(True, False), "$")(0)   ' очаква "A"
    // и с R1C1 получаваше "R1C1" → Split("$") → ("R1C1",) → "R1C1".
    o.set(
        "address",
        crate::value::VbaValue::Str(crate::excel::model::make_addr(row, col)),
    );
    // Пазим и реда/колоната — за `Address(RowAbsolute, ColumnAbsolute)`.
    o.set("row", crate::value::VbaValue::Int(row));
    o.set("column", crate::value::VbaValue::Int(col));
    o.set("value", crate::value::VbaValue::Empty);
    Ok(o)
}
