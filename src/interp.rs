//! Интерпретатор на VBA AST.
//!
//! Изпълнява `Stmt` върху `Env` и оценява `Expr` → `VbaValue`.
//!
//! **Разширяване:**
//! - Нова вградена функция → `builtins::REGISTRY` (без пипане тук).
//! - Нов обект → `objects.rs` (без пипане тук).
//! - Нов statement → клон в `exec_stmt`.
//!
//! `Debug.Print` изходът се събира в `output: Vec<String>`, за да може
//! тестовете да проверяват какво е отпечатано.

use std::cell::RefCell;
use std::rc::Rc;

use crate::ast::*;
use crate::builtins;
use crate::env::{Env, ProcedureTable};
use crate::error::{VbaError, VbaResult};
use crate::objects::{self, VbaObject};
use crate::value::VbaValue;

#[derive(Default)]
pub struct VbaOutput {
    pub lines: Vec<String>,
    /// Текущ ред, който още не е приключен (`Debug.Print "x";`).
    ///
    /// VBA: `;` в края значи „без нов ред“, затова следващият `Print`
    /// продължава на СЪЩИЯ ред. Пазим го тук, докато дойде `Print` без `;`
    /// (тогава отива в `lines`) или краят на процедурата.
    pub pending: String,
}

/// Дефиниция на потребителски клас (от `.cls` или `Class` модул).
#[derive(Debug, Clone, Default)]
pub struct ClassDef {
    /// Име на класа (`clsCounter`)
    pub name: String,
    /// Module-level полета (`Private mCount As Long`)
    pub decls: Vec<crate::ast::Decl>,
    /// Имена на процедурите в класа (квалифицираният ключ е `name.proc`)
    pub proc_names: Vec<String>,
}

/// Цел на `ByRef` аргумент: къде живее стойността след извикването.
///
/// VBA подава по референция само **променливи** (вкл. поле на обект и
/// елемент на масив), не изрази с резултат. Затова `Expr` се класифицира
/// преди извикването (`Interp::ref_target`) и после стойността се записва
/// обратно в `commit`.
#[derive(Debug, Clone)]
enum RefTarget {
    /// Обикновена променлива — пишем директно в нейния слот.
    Slot(crate::env::Slot),
    /// `obj.Prop` — полето на обект (клас: `set_property`; иначе `props`).
    Field {
        obj: VbaValue,
        member: String,
        is_set: bool,
    },
    /// `a(i)` / `a(i, j)` — елемент на масив (`Rc<RefCell<…>>`).
    ArrayElem {
        arr: crate::value::VbaArray,
        idx: Vec<i64>,
    },
    /// `d(k)` — елемент на Collection/Dictionary.
    Indexed { obj_id: usize, key: VbaValue },
}

pub struct Interp {
    pub procedures: ProcedureTable,
    pub env: Env,
    pub output: Rc<RefCell<VbaOutput>>,
    pub objects: Vec<VbaObject>,
    /// Потребителски класове по долно-регистрово име.
    pub classes: std::collections::HashMap<String, ClassDef>,
    /// Потребителски типове (`Type Point ... End Type`) по долно-регистрово име.
    pub udts: std::collections::HashMap<String, crate::ast::UdtDef>,
    /// Константи от `Enum` (име → стойност; `Member` и `Enum.Member`).
    pub consts: std::collections::HashMap<String, VbaValue>,
    /// Заредени `.xlsx` workbook-и (за `Range`, `Cells`, `Worksheets`).
    pub excel: crate::excel::ExcelState,
    /// Стек от With-контексти (имена на променливи или обекти).
    with_stack: Vec<String>,
    /// Име на класа, чийто метод се изпълнява в момента (за sibling calls).
    class_stack: Vec<String>,
    /// Текуща Err стойност (за `Err.Number`, `Err.Description`).
    pub err_value: Option<VbaError>,
    /// Активен `On Error` handler за текущата процедура.
    on_error: Option<OnErrorKind>,
    /// Отворени файлове (`Open`/`Close`/`Print #`/…).
    /// Пясъчникът е `$TEMP/vba_sandbox` — така VBA код не пипа файловете на
    /// потребителя.
    pub files: crate::files::FileTable,
    /// Типове на декларираните променливи (`Dim x As Long` → `"long"`).
    ///
    /// **Защо е нужно:** `Get #` чете `Len(var)` байта, но `Env` пази само
    /// стойности. Типът се знае само от `Dim` декларацията, затова го
    /// запомняме тук при `Stmt::Dim`.
    var_types: std::collections::HashMap<String, String>,
    /// Имена на **фиксираните** масиви (`Dim a(1 To 3)`, `Dim b(10)`).
    ///
    /// **Защо е нужно:** `Erase` се държи различно за двата вида
    /// (learn.microsoft.com, Erase statement):
    ///
    /// * фиксиран → границите остават, елементите се нулират;
    /// * динамичен → паметта се освобождава (`ReDim` е задължителен след това).
    ///
    /// `Env` пази само стойности, а `VbaValue::Array` не помни дали е бил
    /// фиксиран. Затова записваме имената при `Dim` с `bounds`.
    ///
    /// ⚠️ Знае се, че това е приближение: два различни `Dim`-а на едно и също
    /// име в различни процедури делят един запис. За практически код
    /// (масивът е локален за процедурата) разликата не се вижда; ако някога
    /// потрябва точност — картата трябва да е по рамка.
    fixed_arrays: std::collections::HashSet<String>,
    /// Кои обекти вече имат активен frame в стека (за да не си пишат
    /// взаимно полетата при вложено извикване метод→метод).
    ///
    /// Виж бележката при записването на полетата в `call_method_key`.
    class_frames: Vec<usize>,
    /// `Dim x As New <Клас>` — име → име на класа.
    ///
    /// VBA създава инстанцията **при първото ползване** (`Dim b As New CostBook`
    /// сам по себе си не създава обект). Затова `Stmt::Dim` само записва
    /// обещанието тук, а `Expr::Var` / `member_call` го изпълнява
    /// (`Interp::autonew`) — точно преди да опита да достъпи `Empty`.
    autonew: std::collections::HashMap<String, String>,
    /// Разрешено ли е `Shell` да стартира процеси.
    ///
    /// **По подразбиране `false`.** Това е съзнателно: `Shell` е
    /// единствената операция, която изпълнява чужд код на ОС. Файловият
    /// сандбокс пази данните; `allow_shell` пази процесите. Двете са
    /// независими — `--sandbox off` не разрешава `Shell` и обратното.
    ///
    /// Когато е `false`, `Shell` връща `0` и не хвърля грешка, за да не
    /// спира код, който само проверява резултата (`If Shell(x) = 0 Then …`).
    /// Тишината е умишлена, но документирана — не случайност.
    allow_shell: bool,
}

impl Default for Interp {
    fn default() -> Self {
        Self::new()
    }
}

impl Interp {
    /// Нов интерпретатор в **ограничен режим** (пясъчник `%TEMP%\vba_sandbox`).
    ///
    /// Това е режимът по подразбиране и той е правилният за код, на който не
    /// вярваш: VBA програмата не може да пипа файловете на потребителя.
    pub fn new() -> Self {
        Self::with_files(crate::files::FileTable::new(crate::files::default_sandbox()))
    }

    /// **Ограничен режим** с избран пясъчник.
    ///
    /// Полезно, когато искаш кодът да работи върху данни, които слагаш в
    /// конкретна папка, без да даваш достъп до останалото.
    pub fn with_sandbox<P: Into<std::path::PathBuf>>(dir: P) -> Self {
        Self::with_files(crate::files::FileTable::new(dir))
    }

    /// **Свободен режим** — пълен достъп до файловата система.
    ///
    /// Използва се от `--sandbox off`. `dir` е началната текуща директория;
    /// абсолютни пътища навсякъде са разрешени.
    ///
    /// ⚠️ Защитата е изключена. Кодът може да чете, презаписва и трие
    /// всякакви файлове, до които процесът има права. Използвай само за код,
    /// на който вярваш (например собствен проект).
    ///
    /// **Забележка:** това НЕ разрешава `Shell` — файловият достъп и
    /// стартирането на процеси са отделни решения. Искаш `Shell` →
    /// [`Interp::allow_shell`].
    pub fn unrestricted<P: Into<std::path::PathBuf>>(dir: P) -> Self {
        Self::with_files(crate::files::FileTable::unrestricted(dir))
    }

    /// Разрешава `Shell` да стартира процеси (fluent стил).
    ///
    /// ```ignore
    /// let mut interp = Interp::unrestricted("./app").allow_shell();
    /// ```
    ///
    /// ⚠️ `Shell` изпълнява **произволна команда на операционната система**
    /// от името на потребителя. Разрешавай го само за код, който е твой.
    pub fn allow_shell(mut self) -> Self {
        self.allow_shell = true;
        self
    }

    /// Дали `Shell` има право да стартира процеси.
    pub fn shell_allowed(&self) -> bool {
        self.allow_shell
    }

    /// Общ конструктор: всичко останало е еднакво, само таблицата с файлове
    /// се различава. Държи `Interp::new` и вариантите в синхрон.
    fn with_files(files: crate::files::FileTable) -> Self {
        Interp {
            procedures: ProcedureTable::new(),
            env: Env::new(),
            output: Rc::new(RefCell::new(VbaOutput::default())),
            objects: Vec::new(),
            classes: std::collections::HashMap::new(),
            udts: std::collections::HashMap::new(),
            consts: std::collections::HashMap::new(),
            excel: crate::excel::ExcelState::default(),
            with_stack: Vec::new(),
            class_stack: Vec::new(),
            err_value: None,
            on_error: None,
            files,
            var_types: std::collections::HashMap::new(),
            fixed_arrays: std::collections::HashSet::new(),
            class_frames: Vec::new(),
            autonew: std::collections::HashMap::new(),
            // Сигурното по подразбиране. Виж док-коментара на полето.
            allow_shell: false,
        }
    }

    /// Зарежда **проект от няколко модула** в един интерпретатор — както
    /// `VBAProject` в Excel.
    ///
    /// Входът е конкатенация на `.bas`/`.cls` файлове, всеки започващ със
    /// `Attribute VB_Name = "Име"`. Реалният VBA проект е точно това: много
    /// модули в един проект, затова емулаторът трябва да умее да ги зареди
    /// заедно — иначе всеки модул се вижда като „един файл“ и класовете не
    /// могат да викат модулни функции.
    ///
    /// Правилото за вида на модула (както в Excel):
    /// * сегментът съдържа `VERSION 1.0 CLASS` (в началото си) → **клас**:
    ///   процедурите се регистрират като `<Клас>.<Процедура>`, а `decls`
    ///   стават полета на инстанцията;
    /// * иначе → **стандартен модул**: процедурите стават глобални,
    ///   `decls` стават глобални променливи.
    ///
    /// `.cls` файл, който има `VERSION 1.0 CLASS`, но няма `Attribute VB_Name`,
    /// се приема с името на файла (файловото име е това, което Excel показва
    /// в Project Explorer-а).
    pub fn load_project(&mut self, src: &str) -> VbaResult<()> {
        for seg in split_modules(src) {
            self.load(seg)?;
        }
        Ok(())
    }

    /// Парсва source и регистрира всички процедури.
    ///
    /// - `VERSION 1.0 CLASS` модул → клас: методите се регистрират като
    ///   `<class>.<proc>`, а `module.decls` стават полета на инстанцията.
    /// - Обикновен модул → процедурите се регистрират глобално, а
    ///   module-level декларации стават глобални променливи.
    ///
    /// **Дублирани имена на процедури → грешка** (Excel: `Ambiguous name
    /// detected`). За един файл това е компилационна грешка; `load_project`
    /// също го хваща между модулите. Преди дубликатът се презаписваше тихо и
    /// кодът се изпълняваше с **последната** дефиниция (виж
    /// `ProcedureTable::duplicates`).
    pub fn load(&mut self, src: &str) -> VbaResult<()> {
        let module = crate::parser::parse(src)?;

        // UDT дефиниции (`Type Point ... End Type`) — регистрираме ги ВИНАГИ,
        // защото `Dim p As Point` може да е в същия модул.
        for udt in &module.udts {
            self.udts.insert(udt.name.to_lowercase(), udt.clone());
        }
        // Enum стойности → глобални константи (`Red` и `Color.Red`).
        for (name, val) in &module.consts {
            self.consts.insert(name.to_lowercase(), val.clone());
        }

        if module.is_class {
            let class_name = module
                .class_name
                .clone()
                .ok_or_else(|| VbaError::runtime("class without `Attribute VB_Name`"))?;
            let mut proc_names = Vec::new();
            for proc_def in module.procedures {
                // Property Get/Let/Set имат едно и също име → разграничаваме ги
                // с суфикс, иначе вторият ще презапише първия.
                let suffix = match proc_def.kind {
                    ProcedureKind::PropertyGet => "::get",
                    ProcedureKind::PropertyLet => "::let",
                    ProcedureKind::PropertySet => "::set",
                    _ => "",
                };
                let qualified = format!("{}.{}{}", class_name, proc_def.name, suffix);
                proc_names.push(proc_def.name.clone());
                self.procedures.add_qualified(&qualified, proc_def);
            }
            self.classes.insert(
                class_name.to_lowercase(),
                ClassDef {
                    name: class_name,
                    decls: module.decls,
                    proc_names,
                },
            );
            self.check_duplicates()?;
            Ok(())
        } else {
            // Module-level декларации → глобални променливи (инициализирани).
            for d in &module.decls {
                let val = self.init_decl_value(d)?;
                self.env.assign(&d.name, val);
            }
            for proc_def in module.procedures {
                // Property Get/Let/Set имат едно и също име — в Excel това е
                // ЕДНО свойство с два достъпа (B13). За да не се презапишат,
                // ползваме суфикс, както при класовете.
                let suffix = match proc_def.kind {
                    ProcedureKind::PropertyGet => "::get",
                    ProcedureKind::PropertyLet => "::let",
                    ProcedureKind::PropertySet => "::set",
                    _ => "",
                };
                if suffix.is_empty() {
                    self.procedures.add(proc_def);
                } else {
                    let key = format!("{}{}", proc_def.name, suffix);
                    self.procedures.add_qualified(&key, proc_def);
                }
            }
            self.check_duplicates()?;
            Ok(())
        }
    }

    /// Проверява `ProcedureTable::duplicates` и превръща намереното в
    /// compile-грешка, каквато е в Excel (`Ambiguous name detected`).
    ///
    /// ВАЖНО: грешката е с **първата** срещната процедура (по ред на
    /// появата), за да е стабилно съобщението при повторни пускания.
    fn check_duplicates(&self) -> VbaResult<()> {
        match self.procedures.duplicates.first() {
            Some(name) => Err(VbaError::runtime(format!(
                "Ambiguous name detected: `{}` is declared more than once in this project \
                 (Excel: compile error). Rename one of the procedures.",
                name
            ))),
            None => Ok(()),
        }
    }

    /// Зарежда `.xlsx` файл (или байтове) като активен workbook.
    ///
    /// След това `Range("A1")`, `Cells(1,1)`, `Worksheets("Име")` работят върху него.
    pub fn load_workbook(&mut self, data: &[u8]) -> VbaResult<()> {
        let wb = crate::excel::read_xlsx(data)?;
        let idx = self.excel.add(wb);
        self.excel.active = idx;
        Ok(())
    }

    /// Стойността на LastCell/исползвания диапазон — за тестове.
    pub fn workbook(&self, idx: usize) -> Option<&crate::excel::Workbook> {
        self.excel.workbooks.get(idx)
    }

    /// Типът на променлива за binary I/O (`Get #` → `Len(var)`).
    ///
    /// Връща `None`, ако променливата няма `Dim ... As <тип>` (Variant) —
    /// тогава `files::get` ползва `Long` по подразбиране.
    ///
    /// **Защо е нужно:** `Env` пази само стойности. Типът се знае само от
    /// `Dim` декларацията, затова `Stmt::Dim` го записва в `var_types`.
    fn declared_bin_type(&self, name: &str) -> Option<crate::files::BinType> {
        self.var_types
            .get(&name.to_lowercase())
            .and_then(|t| crate::files::BinType::from_vba_type(t))
    }

    /// Декларираният тип на променлива (за `TypeName`/`VarType` и за
    /// `Single` точност).
    ///
    /// Връща `None`, ако името няма `Dim ... As <тип>` (Variant) — тогава
    /// решението се взема само по стойността.
    fn declared_type(&self, name: &str) -> Option<&str> {
        self.var_types.get(&name.to_lowercase()).map(|s| s.as_str())
    }

    /// Дали името е декларирано `As Single`.
    ///
    /// Виж `VbaValue::as_single_precision` за защо това е „минималният
    /// вариант“ на `Single` — пазим едно и също представяне (`Float(f64)`)
    /// и само закръгляме до `f32` точност на присвояване.
    fn is_single(&self, name: &str) -> bool {
        self.declared_type(name)
            .map(|t| t.eq_ignore_ascii_case("single"))
            .unwrap_or(false)
    }

    /// Привежда стойност към декларирания тип на `name`.
    ///
    /// Засега единственото приведение, което прави разлика в **стойността**,
    /// е `Single` (`Dim s As Single` → `s = 0.1` пази `f32(0.1)`).
    /// `Dim i As Long : i = 2.7` в VBA прави банкерско закръгляне — това
    /// остава за бъдеща работа (вж. `TODO.md`).
    fn as_declared_type(&self, name: &str, v: VbaValue) -> VbaValue {
        if self.is_single(name) {
            return v.as_single_precision();
        }
        v
    }

    /// Стойността като текст за печат, с корекция за `Single`.
    ///
    /// `Debug.Print s` в Excel показва `0.1`, а `as_string()` на
    /// `Float(f32 as f64)` дава `0.10000000149011612`. Затова, когато
    /// аргументът е **гола променлива**, декларирана `As Single`, ползваме
    /// `VbaValue::as_single_string` (7 значещи цифри).
    ///
    /// За всичко останало (изрази, литерали) — обикновеният `as_string`,
    /// защото там няма как да знаем типа: `s * 3` в Excel също се печата
    /// като `Double`.
    fn print_value(&mut self, e: &Expr) -> VbaResult<String> {
        let v = self.eval(e)?;
        if let Expr::Var(name) = e {
            if self.is_single(name) {
                if let Some(s) = v.as_single_string() {
                    return Ok(s);
                }
            }
        }
        Ok(v.as_string())
    }

    /// Операнд на `&`: `Single` променлива се превръща в `Str` с 7 значещи
    /// цифри, преди `eval_binop` да я види.
    ///
    /// `eval_binop` е свободна функция (без `self`), затова не може сама да
    /// погледне `var_types`. Тук `self` е налично и знаем името.
    ///
    /// Само за `&` — аритметиката (`s * 3`) трябва да остане числова.
    fn concat_operand(&self, e: &Expr, v: VbaValue) -> VbaValue {
        if let Expr::Var(name) = e {
            if self.is_single(name) {
                if let Some(s) = v.as_single_string() {
                    return VbaValue::Str(s);
                }
            }
        }
        v
    }

    /// Стойност по подразбиране за декларация (масиви се оразмеряват).
    ///
    /// Ако типът е потребителски (`Type Point ...`), се създава **UDT instance**
    /// с всички полета по подразбиране — точно както `Dim p As Point` в VBA.
    ///
    /// **ВАЖНО:** ако декларацията има `init` (module-level `Const` или
    /// `Dim x As Long: x = 5`), той се изчислява ПЪРВО. Без това
    /// `Private Const COL_A As Long = 1` даваше `0` и всеки `arr(COL_A)`
    /// гърмеше с „индекс извън границите".
    ///
    /// Реален случай (реален проект, 10 файла ползват `values(COL_X) = ...`).
    fn init_decl_value(&mut self, d: &crate::ast::Decl) -> VbaResult<VbaValue> {
        if let Some(init) = &d.init {
            return self.eval(init);
        }
        if let Some(dims) = &d.bounds {
            let bounds = self.eval_bounds(dims)?;
            // ВАЖНО: VBA запълва масива с default стойност ПО ТИП, не с `Empty`.
            // `Dim a(1 To 3) As Long` → всички `0`; `As String` → `""`.
            // `Empty` е само за `Variant`. Измерено в реален Excel.
            let fill = default_value(d.type_name.as_deref());
            if bounds.len() == 1 {
                Ok(VbaValue::Array(crate::value::make_array_with(
                    bounds[0].0,
                    bounds[0].1,
                    fill,
                )))
            } else {
                Ok(VbaValue::Array(crate::value::make_array_2d_with(
                    bounds[0].0,
                    bounds[0].1,
                    bounds[1].0,
                    bounds[1].1,
                    fill,
                )))
            }
        } else if d.dynamic {
            Ok(VbaValue::Array(crate::value::make_array(0, -1)))
        } else if let Some(v) = self.try_make_udt(d.type_name.as_deref())? {
            Ok(v)
        } else {
            Ok(default_value(d.type_name.as_deref()))
        }
    }

    /// Ако `type_name` е регистриран UDT → създава инстанция. Иначе `None`.
    ///
    /// Полетата се инициализират рекурсивно (UDT може да съдържа друг UDT).
    fn try_make_udt(&mut self, type_name: Option<&str>) -> VbaResult<Option<VbaValue>> {
        let Some(tn) = type_name else {
            return Ok(None);
        };
        let Some(def) = self.udts.get(&tn.to_lowercase()).cloned() else {
            return Ok(None);
        };
        let mut fields: Vec<(String, VbaValue)> = Vec::with_capacity(def.fields.len());
        for f in &def.fields {
            let v = self.init_decl_value(f)?;
            fields.push((f.name.clone(), v));
        }
        let obj = VbaObject::new_udt(&def.name, fields);
        let id = self.objects.len();
        self.objects.push(obj);
        Ok(Some(VbaValue::Object(id)))
    }

    /// Извиква процедура по име с аргументи.
    ///
    /// Търси в следния ред:
    /// 1. **Процедури от кода** (`self.procedures`) — `Sub`/`Function`.
    /// 2. **Вградени функции** ([`invoke`](Self::invoke)) — `Environ`, `EOF`,
    ///    `MsgBox`, `Err.Raise`, …
    ///
    /// **Защо builtins са втори:** те са в `invoke`, който е `&mut self` и
    /// има достъп до `self.files`/`self.output`. Преди тази поправка
    /// `call("Environ", ...)` даваше Err 35, макар `is_builtin("environ")`
    /// да е `true` — точно разминаването между линтер и runtime.
    pub fn call(&mut self, name: &str, args: &[VbaValue]) -> VbaResult<VbaValue> {
        if let Some(proc) = self.procedures.get(name).cloned() {
            return self.call_def(&proc.def, args);
        }
        // Не е процедура от кода → пробваме вградените (вкл. файловите).
        self.invoke(name, args)
    }

    /// Дали `name` е **процедура-`Sub`** от заредения проект.
    ///
    /// Използва се от `Stmt::ExprStmt`, за да реши дали голо име на собствен
    /// ред е извикване (виж бележката там). Само `Sub`:
    ///
    /// * `Function` на собствен ред е безсмислен израз, но извикването му
    ///   също е безвредно — Excel не прави разлика. Важното е да НЕ
    ///   извикваме `Function`, когато потребителят е написал име на
    ///   променлива: `x` на собствен ред (typo) не бива да вика функция `x`.
    /// * `Property Get` **не** се вика така (само през `obj.Prop`).
    fn is_known_sub(&self, name: &str) -> bool {
        self.procedures
            .get(name)
            .map(|p| p.def.kind == ProcedureKind::Sub)
            .unwrap_or(false)
    }

    /// Ако `name` е `Dim ... As New <Клас>` и още не е инстанциран — създава
    /// обекта и го слага в слота (`Dim b As New CostBook`: обектът се ражда
    /// при **първото ползване**, както в Excel).
    ///
    /// Защо не при `Dim`: VBA е lazy — `Dim b As New CostBook` без достъп до
    /// `b` не вика `Class_Initialize`. Проверено с реален код: поле с
    /// `As New` инициализира, когато му се присвои свойство, не по-рано.
    ///
    /// Зарежда се и когато стойността е `Nothing` (след `Set b = Nothing`),
    /// защото тогава следващият достъп в VBA пак създава нов обект.
    fn autonew(&mut self, name: &str) -> VbaResult<()> {
        let key = name.to_lowercase();
        let Some(class_name) = self.autonew.get(&key).cloned() else {
            return Ok(());
        };
        let needs = match self.env.value(name) {
            None | Some(VbaValue::Empty) | Some(VbaValue::Nothing) => true,
            _ => false,
        };
        if needs {
            let v = self.new_class_instance(&class_name)?;
            self.env.assign(name, v);
        }
        Ok(())
    }

    /// Извиква процедура по име, когато е наличен **AST на аргументите**.
    ///
    /// Разликата от [`call`](Self::call): тук знаем кой аргумент е променлива
    /// (`book`, `obj.List`, `a(i)`), значи можем да го подадем по референция
    /// (`ByRef`), както прави VBA. Израз (`b + 1`, `MakeArr()`) няма къде да
    /// запише резултата — той остава по стойност.
    ///
    /// Вграденият (`builtin`) остава по стойност: те са чисти функции.
    pub(crate) fn call_with_ast(&mut self, name: &str, arg_exprs: &[Expr]) -> VbaResult<VbaValue> {
        let Some(proc) = self.procedures.get(name).cloned() else {
            // Builtin → стойностите са му достатъчни.
            let vals = self.eval_args(arg_exprs)?;
            return self.invoke(name, &vals);
        };

        // 1) Целите се класифицират ПРЕДИ да се изчислят стойностите — трябва
        //    да знаем слотовете/елементите на аргументите.
        let mut targets: Vec<(usize, RefTarget)> = Vec::new();
        let mut slots: Vec<Option<crate::env::Slot>> = Vec::with_capacity(arg_exprs.len());
        for (i, e) in arg_exprs.iter().enumerate() {
            let is_ref = proc.def.param_byref.get(i).copied().unwrap_or(false);
            if !is_ref {
                slots.push(None);
                continue;
            }
            match self.ref_target(e)? {
                Some(RefTarget::Slot(s)) => slots.push(Some(s)),
                Some(t) => {
                    slots.push(None);
                    targets.push((i, t));
                }
                None => slots.push(None),
            }
        }

        // 2) Стойностите за обвързване.
        let vals = self.eval_args(arg_exprs)?;
        self.call_def_impl(&proc.def, &vals, &slots, &targets)
    }

    /// Оценява списък от аргументи в стойности.
    fn eval_args(&mut self, exprs: &[Expr]) -> VbaResult<Vec<VbaValue>> {
        let mut out = Vec::with_capacity(exprs.len());
        for e in exprs {
            out.push(self.eval(e)?);
        }
        Ok(out)
    }

    /// Класифицира израз като „променлива, чиято стойност може да се запише
    /// обратно“ (цел за `ByRef`). `None` за изрази с резултат.
    fn ref_target(&mut self, e: &Expr) -> VbaResult<Option<RefTarget>> {
        match e {
            Expr::Var(name) => Ok(self.env.slot(name).map(RefTarget::Slot)),
            Expr::Paren(inner) => self.ref_target(inner),
            // ------------------------------------------------------------------
            // `a(i)` идва като `Expr::Index` от `parse_postfix`, но и като
            // `Expr::Call` от `parse_call_arg` (името `a` е `Ident`, значи
            // `expr_after_name` прави `Call{a, [i]}`). Двете трябва да дадат
            // една и съща цел, иначе `ByRef` за `a(2)` е тих no-op.
            // ------------------------------------------------------------------
            Expr::Call { name, args } => {
                let Some(VbaValue::Array(arr)) = self.env.value(name) else {
                    return Ok(None);
                };
                let mut idx = Vec::with_capacity(args.len());
                for i in args {
                    idx.push(self.eval(i)?.as_int().unwrap_or(0));
                }
                Ok(Some(RefTarget::ArrayElem { arr, idx }))
            }
            Expr::Index { target, index } => {
                let base = self.eval(target)?;
                let mut idx = Vec::with_capacity(index.len());
                for i in index {
                    idx.push(self.eval(i)?.as_int().unwrap_or(0));
                }
                match base {
                    VbaValue::Array(arr) => Ok(Some(RefTarget::ArrayElem { arr, idx })),
                    VbaValue::Object(id) => {
                        let key = idx
                            .first()
                            .map(|n| VbaValue::Int(*n))
                            .unwrap_or(VbaValue::Empty);
                        Ok(Some(RefTarget::Indexed { obj_id: id, key }))
                    }
                    _ => Ok(None),
                }
            }
            Expr::Member { target, member } => {
                let obj = self.eval(target)?;
                Ok(Some(RefTarget::Field {
                    obj,
                    member: member.clone(),
                    is_set: false,
                }))
            }
            _ => Ok(None),
        }
    }

    fn call_def(&mut self, def: &ProcedureDef, args: &[VbaValue]) -> VbaResult<VbaValue> {
        // Без AST (напр. `Interp::call` отвън) няма слотове → всичко по стойност.
        let targets: Vec<(usize, RefTarget)> = Vec::new();
        let slots: Vec<Option<crate::env::Slot>> = vec![None; args.len()];
        self.call_def_impl(def, args, &slots, &targets)
    }
    /// Записва стойността на `ByRef` аргумент обратно в мястото, откъдето е
    /// дошла (това е разликата между `ByRef` и `ByVal`).
    fn commit_ref(&mut self, target: &RefTarget, v: VbaValue) -> VbaResult<()> {
        match target {
            RefTarget::Slot(slot) => {
                *slot.borrow_mut() = v;
                Ok(())
            }
            RefTarget::Field {
                obj,
                member,
                is_set,
            } => {
                if let VbaValue::Object(id) = obj {
                    let id = *id;
                    if self.is_class_instance(id) {
                        return self.set_property(id, member, v, *is_set);
                    }
                    self.objects[id].set(member, v);
                    return Ok(());
                }
                Err(VbaError::runtime(format!(
                    "ByRef: `{}` is not an object and cannot receive the value",
                    member
                )))
            }
            RefTarget::ArrayElem { arr, idx } => {
                let mut data = arr.borrow_mut();
                let res = match idx.len() {
                    1 => data.set(idx[0], v),
                    2 => data.set2(idx[0], idx[1], v),
                    _ => Err(()),
                };
                res.map_err(|_| VbaError::runtime("ByRef: array index out of bounds"))
            }
            RefTarget::Indexed { obj_id, key } => {
                let id = *obj_id;
                let tn = self.objects[id].type_name.to_lowercase();
                if tn == "dictionary" || tn == "collection" {
                    self.index_set(id, key.clone(), v)
                } else {
                    self.objects[id].set(&key.as_string(), v);
                    Ok(())
                }
            }
        }
    }
    /// Тялото на извикването: обхвати, параметри (вкл. `ByRef`), изпълнение и
    /// запис обратно на `ByRef` аргументите.
    fn call_def_impl(
        &mut self,
        def: &ProcedureDef,
        args: &[VbaValue],
        slots: &[Option<crate::env::Slot>],
        targets: &[(usize, RefTarget)],
    ) -> VbaResult<VbaValue> {
        // ------------------------------------------------------------------
        // Обхвати на процедурата (както в VBA)
        // ------------------------------------------------------------------
        //
        // VBA има две нива на локални променливи:
        //   * `Argument` обхват — параметрите и `Function`-ското име (`proc`);
        //   * `Local` обхват — `Dim` в тялото. Той **вижда** `Argument`,
        //     затова `Dim x` в процедура, която има параметър `x`, е
        //     `Ambiguous name detected`; ние приближаваме с предимство на
        //     локалния, но параметърът остава достъпен.
        //
        // Глобалният обхват (`scopes[0]`) остава видим — module-level `Dim`
        // и `Public x` се споделят от всички процедури. **`Local` гледа
        // само надолу**, значи `Dim i` в процедура не пипа глобалното `i`.
        self.env.push_scope(); // Local
        self.env.push_scope(); // Argument

        // `ParamArray` — всички аргументи от позицията на последния параметър
        // нататък се събират в един масив (0-based Variant()).
        //
        //   Function SumAll(ParamArray nums() As Variant)
        //   SumAll(1, 2, 3)   →  nums = Array(1, 2, 3)
        //
        // Без това `nums` получаваше само първия аргумент (`1`) и
        // `For Each v In nums` гърмеше с "'Long' is not a collection".
        let pa_index = if def.has_param_array {
            def.params.len().checked_sub(1)
        } else {
            None
        };
        for (i, p) in def.params.iter().enumerate() {
            let v = if Some(i) == pa_index {
                // ParamArray: всички останали аргументи → 0-based масив.
                let rest: Vec<VbaValue> = args.iter().skip(i).cloned().collect();
                VbaValue::Array(std::rc::Rc::new(std::cell::RefCell::new(
                    crate::value::VbaArrayData::with_lb(0, rest),
                )))
            } else if let Some(arg) = args.get(i) {
                // Подаден аргумент печели — НО `Empty` значи „не е подаден“
                // (`Foo a, , c`), затова при `Empty` взимаме default-а.
                if matches!(arg, VbaValue::Empty) {
                    match def.param_defaults.get(i).and_then(|d| d.as_ref()) {
                        Some(expr) => self.eval(expr)?,
                        None => arg.clone(),
                    }
                } else {
                    arg.clone()
                }
            } else {
                // Липсващ аргумент → default стойност, ако има.
                match def.param_defaults.get(i).and_then(|d| d.as_ref()) {
                    Some(expr) => self.eval(expr)?,
                    None => VbaValue::Empty,
                }
            };
            self.env.define(p, v);
        }
        // ------------------------------------------------------------------
        // `ByRef` — VBA подава аргументите по референция
        // ------------------------------------------------------------------
        //
        // VBA: параметър без модификатор (или с `ByRef`) е референция към
        // променливата на викащия. Затова `Sub AddLot(ByRef b As Variant)` с
        // `b = 10` / `ReDim b(5)` променя викащата променлива.
        //
        // Преди това емулаторът подаваше копие и промяната изчезваше
        // **без грешка** — тихо грешен резултат (`qty=0` вместо `10`).
        //
        // Сега параметърът получава СЪЩИЯ слот (`Env::define_slot`), значи
        // `assign`/`ReDim` в тялото пишат направо в променливата на викащия.
        // Подава се само когато аргументът е прост път до променлива
        // (`book`, `obj.List`, `a(i)`) — израз (`AddLot b + 1, 10`) няма
        // слот и остава ByVal, както в VBA за изрази с резултат.
        for (i, slot) in slots.iter().enumerate() {
            if Some(i) == pa_index {
                continue;
            }
            if !def.param_byref.get(i).copied().unwrap_or(false) {
                continue;
            }
            if let Some(slot) = slot {
                self.env.define_slot(&def.params[i], slot.clone());
            }
        }
        if def.kind.returns_value() {
            self.env.define(&def.name, VbaValue::Empty);
        }

        // Запазваме предишния on_error/err, за да ги възстановим след извикването
        // (всяка процедура има собствен error handler scope).
        let saved_on_error = std::mem::take(&mut self.on_error);
        let saved_err = self.err_value.take();

        let result = self.exec_procedure_body(&def.body);
        let ret = self.env.get_or_empty(&def.name);
        // ⚠️ Стойностите на `ByRef` аргументите трябва да се прочетат
        // ПРЕДИ `pop_scope()` — след това scope-овете на процедурата вече ги
        // няма и `env.value("x")` връща `Empty` (→ 0). Точно този капан
        // направи `a(2)` = 0 вместо 11 (виж `bug74_byref_array_element_…`).
        let ref_values: Vec<(usize, VbaValue)> = targets
            .iter()
            .map(|(i, _)| (*i, self.env.get_or_empty(&def.params[*i])))
            .collect();
        self.env.pop_scope(); // Argument
        self.env.pop_scope(); // Local

        // Изчистваме „отворения“ ред (`Debug.Print "x";`) при край на
        // процедурата — иначе последният ред изчезва от изхода.
        {
            let mut out = self.output.borrow_mut();
            if !out.pending.is_empty() {
                let done = std::mem::take(&mut out.pending);
                out.lines.push(done);
            }
        }

        self.on_error = saved_on_error;
        self.err_value = saved_err;

        // ------------------------------------------------------------------
        // `ByRef`: записваме стойността обратно в целта на викащия.
        // ------------------------------------------------------------------
        //
        // Изрази като `obj.Field` / `a(i)` не са слот — те се записват тук.
        // Прави се и при грешка (частичната промяна остава, както в VBA).
        for (n, (_, target)) in targets.iter().enumerate() {
            let v = ref_values[n].1.clone();
            self.commit_ref(target, v)?;
        }

        match result {
            Ok(_) => Ok(if def.kind.returns_value() {
                ret
            } else {
                VbaValue::Empty
            }),
            Err(e) => Err(e),
        }
    }

    /// Създава инстанция на потребителски клас: инициализира полетата от
    /// `module.decls` и извиква `Class_Initialize` (ако има).
    fn new_class_instance(&mut self, class_name: &str) -> VbaResult<VbaValue> {
        let cdef = self
            .classes
            .get(&class_name.to_lowercase())
            .cloned()
            .ok_or_else(|| VbaError::runtime(format!("New {}: unknown class", class_name)))?;

        let mut obj = VbaObject::new_class(&cdef.name);
        for d in &cdef.decls {
            let v = self.init_decl_value(d)?;
            obj.set(&d.name, v);
        }
        let id = self.objects.len();
        self.objects.push(obj);

        // Class_Initialize
        let has_init = cdef
            .proc_names
            .iter()
            .any(|n| n.eq_ignore_ascii_case("Class_Initialize"));
        if has_init {
            let obj_val = VbaValue::Object(id);
            self.call_method(&obj_val, "Class_Initialize", &[])?;
        }
        Ok(VbaValue::Object(id))
    }

    /// Извиква метод на инстанция по кратко име (Sub/Function).
    /// За Property Get/Let/Set ползвай `call_method_key` с точния ключ.
    fn call_method(
        &mut self,
        obj_val: &VbaValue,
        proc_name: &str,
        args: &[VbaValue],
    ) -> VbaResult<VbaValue> {
        let id = match obj_val {
            VbaValue::Object(id) => *id,
            _ => {
                return Err(VbaError::runtime(format!(
                    "{}: call on a non-object",
                    proc_name
                )))
            }
        };
        let class_name = match self.objects.get(id).and_then(|o| o.class_name.clone()) {
            Some(c) => c,
            None => {
                return Err(VbaError::runtime(format!(
                    "{}: object is not a user-defined class",
                    proc_name
                )))
            }
        };
        let key = format!("{}.{}", class_name, proc_name);
        self.call_method_key(obj_val, &key, args)
    }

    /// Извиква метод на инстанция по **точен** квалифициран ключ
    /// (напр. `clsBox2.Value::get`). Подготвя scope с `Me` + полетата на
    /// обекта, изпълнява тялото и записва обратно променените полета.
    fn call_method_key(
        &mut self,
        obj_val: &VbaValue,
        qualified: &str,
        args: &[VbaValue],
    ) -> VbaResult<VbaValue> {
        let id = match obj_val {
            VbaValue::Object(id) => *id,
            _ => {
                return Err(VbaError::runtime(format!(
                    "{}: call on a non-object",
                    qualified
                )))
            }
        };
        let class_name = match self.objects.get(id).and_then(|o| o.class_name.clone()) {
            Some(c) => c,
            None => {
                return Err(VbaError::runtime(format!(
                    "{}: object is not a user-defined class",
                    qualified
                )))
            }
        };
        let proc = self.procedures.get(qualified).cloned().ok_or_else(|| {
            VbaError::runtime(format!("class {} has no '{}'", class_name, qualified))
        })?;

        // Scope с Me + полетата
        self.env.push_scope();
        self.env.define("me", VbaValue::Object(id));
        let fields: Vec<(String, VbaValue)> = {
            let obj = &self.objects[id];
            obj.props
                .iter()
                .map(|(k, v)| (k.clone(), v.clone()))
                .collect()
        };
        for (name, val) in &fields {
            self.env.define(name, val.clone());
        }
        for (i, p) in proc.def.params.iter().enumerate() {
            let v = args.get(i).cloned().unwrap_or(VbaValue::Empty);
            self.env.define(p, v);
        }
        if proc.def.kind.returns_value() {
            self.env.define(&proc.def.name, VbaValue::Empty);
        }

        let saved_on_error = std::mem::take(&mut self.on_error);
        let saved_err = self.err_value.take();

        self.class_stack.push(class_name.clone());
        self.class_frames.push(id);
        let result = self.exec_procedure_body(&proc.def.body);
        self.class_frames.pop();
        self.class_stack.pop();
        let ret = self.env.value(&proc.def.name).unwrap_or(VbaValue::Empty);

        // Записваме обратно полетата (state на инстанцията).
        //
        // ⚠️ ВАЖНО: само ако това е НАЙ-ВЪНШНИЯТ извикващ за този обект.
        //
        // Проблемът (измерен): метод A вика метод B на СЪЩИЯ обект. И двата
        // получават копие на полетата в своя scope. B записва `mA = 2` в
        // обекта, после A излиза и записва СВОЕТО (старо) копие обратно →
        // `mA` се връща на 1. Резултат: `outer` пише поле, `inner` също, и
        // печели този, който излезе последен.
        //
        // Затова вътрешният frame (вече има запис за същия обект в
        // `class_frames`) НЕ записва полета — той само чете адаптираното
        // състояние. Най-външният frame записва всичко.
        //
        // Забележка: това не е пълна референция-семантика (`Me` полетата
        // все още са копие в scope), но премахва загубата на запис, която
        // реалният код среща (`Withdraw` вътре в `TryWithdraw`).
        let is_outermost_frame = !self.class_frames.contains(&id);
        if is_outermost_frame {
            for (name, _) in &fields {
                if let Some(v) = self.env.value(name) {
                    self.objects[id].set(name, v);
                }
            }
        }
        // ⚠️ Вътрешният frame трябва да прехвърли стойностите след `pop_scope`,
        // иначе чете СВОЕТО копие и записва същото обратно.
        let inner_changes: Vec<(String, VbaValue)> = if is_outermost_frame {
            Vec::new()
        } else {
            fields
                .iter()
                .filter_map(|(name, _)| self.env.value(name).map(|v| (name.clone(), v)))
                .collect()
        };
        self.env.pop_scope();
        for (name, v) in inner_changes {
            self.env.assign(&name, v);
        }

        self.on_error = saved_on_error;
        self.err_value = saved_err;

        result?;
        Ok(if proc.def.kind.returns_value() {
            ret
        } else {
            VbaValue::Empty
        })
    }

    /// Оценява списък от граници `(lower, upper)` (1 или 2 размерности).
    fn eval_bounds(&mut self, dims: &[(Expr, Expr)]) -> VbaResult<Vec<(i64, i64)>> {
        let mut out = Vec::with_capacity(dims.len());
        for (lower, upper) in dims {
            let lo = self.eval(lower)?.as_int().unwrap_or(0);
            let hi = self.eval(upper)?.as_int().unwrap_or(0);
            out.push((lo, hi));
        }
        Ok(out)
    }

    /// Изпълнява тялото на процедура с прихващане на грешки.
    ///
    /// - Събира labels → индекс за `On Error GoTo`.
    /// - При грешка: `Resume Next` → следващ; `GoTo label` → скача на label;
    ///   `GoTo 0`/няма handler → връща Err нагоре.
    fn exec_procedure_body(&mut self, body: &[Stmt]) -> VbaResult<ControlFlow> {
        // Index of first label (for jump)
        let mut labels: std::collections::HashMap<String, usize> = std::collections::HashMap::new();
        for (i, stmt) in body.iter().enumerate() {
            if let Stmt::Label { name } = stmt {
                labels.insert(name.to_lowercase(), i);
            }
        }

        let mut i: usize = 0;
        // ВАЖНО: `last_error_at` е ЛОКАЛЕН за процедурата, не поле на `Interp`.
        // Преди беше поле → при вложени процедури сочеше към чужд ред
        // (безкраен цикъл при `Resume Next`). Проверено срещу реален Excel.
        let mut last_error_at: Option<usize> = None;
        loop {
            if i >= body.len() {
                break;
            }
            let stmt = &body[i];
            match self.exec_stmt(stmt) {
                Ok(ControlFlow::Normal) => {
                    i += 1;
                }
                Ok(ControlFlow::Resume) => {
                    // Рестартирай сгрешилия statement
                    if let Some(err_at) = last_error_at {
                        i = err_at;
                        last_error_at = None;
                    } else {
                        i += 1;
                    }
                }
                Ok(ControlFlow::ResumeNext) => {
                    if let Some(err_at) = last_error_at {
                        i = err_at + 1;
                        last_error_at = None;
                    } else {
                        i += 1;
                    }
                }
                Ok(ControlFlow::GoTo(label)) => {
                    if let Some(&j) = labels.get(&label.to_lowercase()) {
                        i = j + 1; // skip the Label statement itself
                    } else {
                        return Err(VbaError::runtime(format!(
                            "GoTo: no label '{}' in the procedure",
                            label
                        )));
                    }
                }
                Ok(other) => return Ok(other),
                Err(e) => {
                    // Записваме грешката
                    self.err_value = Some(e.clone());
                    last_error_at = Some(i);
                    let handler = self.on_error.clone();
                    match handler {
                        Some(OnErrorKind::ResumeNext) => {
                            i += 1;
                        }
                        Some(OnErrorKind::GoTo(label)) => {
                            if let Some(&j) = labels.get(&label.to_lowercase()) {
                                i = j + 1; // skip the Label statement itself
                            } else {
                                return Err(e);
                            }
                        }
                        _ => return Err(e),
                    }
                }
            }
        }
        Ok(ControlFlow::Normal)
    }

    fn exec_block(&mut self, body: &[Stmt]) -> VbaResult<ControlFlow> {
        for stmt in body {
            match self.exec_stmt(stmt)? {
                ControlFlow::Normal => continue,
                other => return Ok(other),
            }
        }
        Ok(ControlFlow::Normal)
    }

    fn exec_stmt(&mut self, stmt: &Stmt) -> VbaResult<ControlFlow> {
        match stmt {
            Stmt::Nop => Ok(ControlFlow::Normal),
            Stmt::Label { .. } => Ok(ControlFlow::Normal),
            Stmt::GoTo { label } => Ok(ControlFlow::GoTo(label.clone())),
            Stmt::ExprStmt { expr } => {
                // ------------------------------------------------------------------
                // Голо име на собствен ред, което е **процедура от друг модул**
                // ------------------------------------------------------------------
                //
                // Парсерът не може да знае за процедурите в другите модули
                // (той вижда само своя файл — `known_subs`), затова там такова
                // име става `ExprStmt { Var(name) }`. За `Public Sub Inc()` в
                // друг модул това значеше: четем (несъществуваща) променлива
                // `Inc` → `Empty` → **нищо не се извиква и няма грешка**.
                //
                // Реален ефект (докладван): агрегатор вика тестова група от
                // друг модул → всяка проверка се губи тихо → отчет
                // „TOTAL: 0 PASS, 0 FAIL“, exit 0 — зелен пакет, който не е
                // тествал нищо.
                //
                // Excel: голо име на собствен ред е извикване. Затова тук,
                // където `self.procedures` е известна, го извикваме. Само за
                // `Sub` (процедура без върната стойност): `TryMoneyValue = True`
                // е присвояване и не минава оттук (то е `Stmt::Assign`).
                if let Expr::Var(name) = expr {
                    if !name.starts_with('.') && self.is_known_sub(name) {
                        return match self.call_with_ast(name, &[]) {
                            Ok(_) => Ok(ControlFlow::Normal),
                            Err(e) => Err(e),
                        };
                    }
                }
                self.eval(expr)?;
                Ok(ControlFlow::Normal)
            }
            Stmt::OnError { kind } => {
                match kind {
                    OnErrorKind::GoToZero | OnErrorKind::ResumeNext | OnErrorKind::GoTo(_) => {
                        self.on_error = Some(kind.clone());
                    }
                }
                Ok(ControlFlow::Normal)
            }
            Stmt::Resume { kind } => {
                // MVP: `Resume`/`Resume Next` в процедурния цикъл не се поддържа
                // директно тук (трябва да върне контрола на exec_procedure_body).
                // Връщаме специален ControlFlow, който body-цикълът обработва.
                Ok(match kind {
                    ResumeKind::Next => ControlFlow::ResumeNext,
                    ResumeKind::Normal => ControlFlow::Resume,
                })
            }

            // ------------------------------------------------------------------
            // Файлов I/O — изпълнението е в `src/files.rs` (FileTable).
            // Тук само делегираме; `self.files` държи отворените файлове.
            // ------------------------------------------------------------------
            Stmt::Open {
                path,
                mode,
                file_num,
            } => {
                let p = self.eval(path)?.as_string();
                let n = self.eval(file_num)?.as_int().unwrap_or(0);
                self.files.open(&p, *mode, n)?;
                Ok(ControlFlow::Normal)
            }
            Stmt::CloseFiles { file_num } => {
                match file_num {
                    Some(e) => {
                        let n = self.eval(e)?.as_int().unwrap_or(0);
                        self.files.close(n)?;
                    }
                    None => self.files.close_all(),
                }
                Ok(ControlFlow::Normal)
            }
            Stmt::PrintFile {
                file_num,
                parts,
                trailing,
            } => {
                let n = self.eval(file_num)?.as_int().unwrap_or(0);
                let mut vals = Vec::with_capacity(parts.len());
                for p in parts {
                    vals.push(self.eval(p)?);
                }
                self.files.print(n, &vals, *trailing)?;
                Ok(ControlFlow::Normal)
            }
            Stmt::WriteFile { file_num, parts } => {
                let n = self.eval(file_num)?.as_int().unwrap_or(0);
                let mut vals = Vec::with_capacity(parts.len());
                for p in parts {
                    vals.push(self.eval(p)?);
                }
                self.files.write(n, &vals)?;
                Ok(ControlFlow::Normal)
            }
            Stmt::LineInputFile { file_num, target } => {
                let n = self.eval(file_num)?.as_int().unwrap_or(0);
                let line = self.files.line_input(n)?;
                self.env.assign(target, VbaValue::Str(line));
                Ok(ControlFlow::Normal)
            }
            Stmt::InputFile { file_num, targets } => {
                let n = self.eval(file_num)?.as_int().unwrap_or(0);
                let vals = self.files.input_values(n, targets.len())?;
                for (t, v) in targets.iter().zip(vals) {
                    self.env.assign(t, v);
                }
                Ok(ControlFlow::Normal)
            }
            Stmt::SeekFile { file_num, pos } => {
                let n = self.eval(file_num)?.as_int().unwrap_or(0);
                let p = self.eval(pos)?.as_int().unwrap_or(1);
                self.files.seek(n, p)?;
                Ok(ControlFlow::Normal)
            }
            Stmt::GetFile {
                file_num,
                pos,
                target,
            } => {
                let n = self.eval(file_num)?.as_int().unwrap_or(0);
                let p = match pos {
                    Some(e) => Some(self.eval(e)?.as_int().unwrap_or(1)),
                    None => None,
                };
                // Типът идва от `Dim` декларацията (измерено: `Len(var)`).
                let ty = self.declared_bin_type(target);
                let v = self.files.get(n, p, target, ty)?;
                self.env.assign(target, v);
                Ok(ControlFlow::Normal)
            }
            Stmt::PutFile {
                file_num,
                pos,
                value,
            } => {
                let n = self.eval(file_num)?.as_int().unwrap_or(0);
                let p = match pos {
                    Some(e) => Some(self.eval(e)?.as_int().unwrap_or(1)),
                    None => None,
                };
                let v = self.eval(value)?;
                // За `Put` типът идва от самата стойност (измерено: `Put #f, , 42`
                // пише 4 байта Long, `Put #f, , "ABCDE"` пише 5).
                self.files.put(n, p, &v, None)?;
                Ok(ControlFlow::Normal)
            }
            Stmt::Dim { decls } => {
                for d in decls {
                    // Запомняме ТИПА (нужен за `Get #` → `Len(var)`).
                    // Измерено в Excel: `Long`=4, `Integer`=2, `Boolean`=2,
                    // `Double`=8, `String * N`=N.
                    if let Some(t) = &d.type_name {
                        self.var_types.insert(d.name.to_lowercase(), t.clone());
                    }
                    // `Dim x As New <Клас>` — VBA създава обекта при ПЪРВИЯ
                    // достъп, не тук. Затова само записваме обещанието;
                    // `Interp::autonew` го изпълнява при четене.
                    if d.as_new {
                        if let Some(t) = &d.type_name {
                            self.autonew.insert(d.name.to_lowercase(), t.clone());
                        }
                    }
                    // `Dim a(1 To 3)` / `Dim b(10)` — ФИКСИРАН масив: `Erase`
                    // трябва да нулира елементите, а не да го освободи.
                    if d.bounds.is_some() {
                        self.fixed_arrays.insert(d.name.to_lowercase());
                    }
                    let val = if d.init.is_some() {
                        // `Const X = 1` — стойността се изчислява веднага.
                        self.eval(d.init.as_ref().unwrap())?
                    } else {
                        // Масиви / UDT / стойност по подразбиране.
                        self.init_decl_value(d)?
                    };
                    self.env.define(&d.name, val);
                }
                Ok(ControlFlow::Normal)
            }
            Stmt::Assign { target, value, .. } | Stmt::Let { target, value } => {
                let v = self.eval(value)?;
                // `Dim s As Single` → закръгляме до `f32` точност, както Excel.
                let v = self.as_declared_type(target, v);
                self.env.assign(target, v);
                Ok(ControlFlow::Normal)
            }
            // `Erase arr` — семантиката зависи от вида на масива.
            //
            // learn.microsoft.com (Erase statement):
            //   * фиксиран → границите остават; елементите стават 0/""/Empty.
            //   * динамичен → паметта се освобождава (преди `ReDim` масивът
            //     е празен).
            //
            // Преди беше `Assign { value: Empty }`, значи и фиксираният масив
            // изчезваше и `LBound(a)` гърмеше с `Err 13`. Виж `_FIXED.md` бъг 58.
            Stmt::Erase { target } => {
                let is_fixed = self.fixed_arrays.contains(&target.to_lowercase());
                if is_fixed {
                    // Нулираме елементите на място (споделеният `Rc` се вижда
                    // отвсякъде), без да пипаме границите.
                    let fill = default_value(
                        self.var_types
                            .get(&target.to_lowercase())
                            .map(|s| s.as_str()),
                    );
                    if let Some(VbaValue::Array(a)) = self.env.value(target) {
                        let mut d = a.borrow_mut();
                        for it in d.items.iter_mut() {
                            *it = fill.clone();
                        }
                    }
                } else {
                    self.env
                        .assign(target, VbaValue::Array(crate::value::make_array(0, -1)));
                }
                Ok(ControlFlow::Normal)
            }
            Stmt::IndexAssign {
                target,
                index,
                value,
            } => {
                let mut idx = Vec::with_capacity(index.len());
                for e in index {
                    idx.push(self.eval(e)?.as_int().unwrap_or(0));
                }
                let v = self.eval(value)?;
                let arr = match self.env.value(target) {
                    Some(VbaValue::Array(a)) => a,
                    Some(VbaValue::Empty) => {
                        return Err(VbaError::runtime(format!(
                            "IndexAssign: '{}' is not an array",
                            target
                        )))
                    }
                    Some(_) => {
                        return Err(VbaError::runtime(format!(
                            "IndexAssign: '{}' is not an array",
                            target
                        )))
                    }
                    None => {
                        return Err(VbaError::runtime(format!(
                            "IndexAssign: '{}' is not defined",
                            target
                        )))
                    }
                };
                let mut data = arr.borrow_mut();
                let res = if idx.len() == 1 {
                    data.set(idx[0], v)
                } else if idx.len() == 2 {
                    data.set2(idx[0], idx[1], v)
                } else {
                    return Err(VbaError::runtime(format!(
                        "IndexAssign: '{}' - expected 1 or 2 indices, got {}",
                        target,
                        idx.len()
                    )));
                };
                if res.is_err() {
                    let dims: Vec<String> = (0..data.ndims as usize)
                        .map(|k| {
                            let (l, u) = data.dims[k];
                            format!("{}..{}", l, u)
                        })
                        .collect();
                    return Err(VbaError::runtime(format!(
                        "IndexAssign: indices {:?} out of bounds ({})",
                        idx,
                        dims.join(", ")
                    )));
                }
                Ok(ControlFlow::Normal)
            }
            Stmt::ReDim {
                target,
                bounds,
                preserve,
            } => {
                let new_bounds = self.eval_bounds(bounds)?;
                // Типът на масива идва от `Dim a() As Long` — иначе е Variant.
                let fill = default_value(
                    self.var_types
                        .get(&target.to_lowercase())
                        .map(|s| s.as_str()),
                );
                let new_vec = if *preserve {
                    // VBA: при 2D `Preserve` може да се променя само ПОСЛЕДНАТА
                    // размерност; при 1D — размерността.
                    let existing = self.env.value(target);
                    let (old_dims, old_ndims, items) = match existing {
                        Some(VbaValue::Array(a)) => {
                            let d = a.borrow();
                            (d.dims, d.ndims, d.items.clone())
                        }
                        _ => ([(0, -1), (0, 0)], 1u8, Vec::new()),
                    };
                    if old_ndims != new_bounds.len() as u8 {
                        return Err(VbaError::runtime(format!(
                            "ReDim Preserve: cannot change the number of dimensions of '{}' ({} -> {})",
                            target,
                            old_ndims,
                            new_bounds.len()
                        )));
                    }
                    if new_bounds.len() == 2 && old_dims[0] != new_bounds[0] {
                        return Err(VbaError::runtime(format!(
                            "ReDim Preserve: only the last dimension of '{}' can change",
                            target
                        )));
                    }
                    resize_preserve(old_dims, old_ndims, &items, &new_bounds)
                } else {
                    let (l1, u1) = new_bounds[0];
                    if new_bounds.len() == 1 {
                        crate::value::VbaArrayData::with_lb(
                            l1,
                            (0..(u1 - l1 + 1).max(0) as usize)
                                .map(|_| fill.clone())
                                .collect(),
                        )
                    } else {
                        let (l2, u2) = new_bounds[1];
                        let rows = (u1 - l1 + 1).max(0) as usize;
                        let cols = (u2 - l2 + 1).max(0) as usize;
                        crate::value::VbaArrayData {
                            dims: [(l1, u1), (l2, u2)],
                            ndims: 2,
                            items: vec![fill.clone(); rows * cols],
                        }
                    }
                };
                let arr = std::rc::Rc::new(std::cell::RefCell::new(new_vec));
                self.env.assign(target, VbaValue::Array(arr));
                Ok(ControlFlow::Normal)
            }
            Stmt::Set { target, value } => {
                let v = self.eval(value)?;
                self.env.assign(target, v);
                Ok(ControlFlow::Normal)
            }
            // `d(k1)(k2) = v` / `Set d(k1)(k2) = obj` — вложено индексиране.
            //
            // Идея: `target` е `Index { target: Index { Var(d), [k1] }, [k2] }`.
            // Родителят е `Index{…, [k1]}`; последният ключ е `[k2]`.
            // Затова: изчисляваме родителя (който връща Object) и пишем по k2.
            Stmt::IndexTargetAssign {
                target,
                value,
                is_set,
            } => {
                let v = self.eval(value)?;
                // Разгъваме target-а до (родителски израз, последен ключ).
                let (parent, key_expr) = split_last_index(target).ok_or_else(|| {
                    VbaError::runtime("IndexTargetAssign: target is not `expr(key)`")
                })?;
                let parent_val = self.eval(&parent)?;
                let key = self.eval(&key_expr)?;
                match &parent_val {
                    VbaValue::Object(id) => {
                        let id = *id;
                        let tn = self.objects[id].type_name.to_lowercase();
                        if tn == "dictionary" || tn == "collection" {
                            self.index_set(id, key, v)?;
                        } else {
                            // `obj(k).Prop` вече минава през MemberAssign; тук
                            // стигаме само за непознат обектен тип.
                            self.objects[id].set(&key.as_string(), v);
                        }
                        Ok(ControlFlow::Normal)
                    }
                    VbaValue::Array(arr) => {
                        let mut data = arr.borrow_mut();
                        if data.set(key.as_int().unwrap_or(0), v).is_err() {
                            return Err(VbaError::runtime(
                                "IndexTargetAssign: index out of bounds",
                            ));
                        }
                        Ok(ControlFlow::Normal)
                    }
                    _ => Err(VbaError::runtime(format!(
                        "IndexTargetAssign: parent is not an object/array (is_set={})",
                        is_set
                    ))),
                }
            }
            //
            // Семантика (VBA):
            //   * Dictionary → `d.Item(k) = v` (създава ключа, ако липсва);
            //   * Collection  → `d.Item(k) = v` (само съществуващ; иначе грешка);
            //   * масив       → същото като `IndexAssign`.
            //
            // Измерено срещу реален Excel (ProbeDict.bas): `d(k) = v` на
            // Dictionary ДОБАВЯ ключа (`d.Exists(k)` → `True`, `d.Count` → +1).
            Stmt::SetIndexAssign {
                target,
                index,
                value,
                is_set: _,
            } => {
                let v = self.eval(value)?;
                let obj = match self.env.value(target) {
                    Some(o) => o,
                    None => {
                        return Err(VbaError::runtime(format!(
                            "'{}' is not defined (SetIndexAssign)",
                            target
                        )))
                    }
                };
                match &obj {
                    VbaValue::Object(id) => {
                        let id = *id;
                        let type_name = self.objects[id].type_name.to_lowercase();
                        if type_name == "dictionary" || type_name == "collection" {
                            let key = if index.len() == 1 {
                                self.eval(&index[0])?
                            } else {
                                return Err(VbaError::runtime(format!(
                                    "'{}'(...): expected 1 key, got {}",
                                    target,
                                    index.len()
                                )));
                            };
                            self.index_set(id, key, v)?;
                            return Ok(ControlFlow::Normal);
                        }
                        // Член на обект с индекс — `obj(i).Prop` се обработва
                        // като MemberAssign; тук стигаме само при непознат тип.
                        Err(VbaError::runtime(format!(
                            "'{}'(...): only Dictionary/Collection support write by key",
                            target
                        )))
                    }
                    VbaValue::Array(arr) => {
                        let mut idx = Vec::with_capacity(index.len());
                        for e in index {
                            idx.push(self.eval(e)?.as_int().unwrap_or(0));
                        }
                        let mut data = arr.borrow_mut();
                        let res = if idx.len() == 1 {
                            data.set(idx[0], v)
                        } else if idx.len() == 2 {
                            data.set2(idx[0], idx[1], v)
                        } else {
                            return Err(VbaError::runtime(format!(
                                "'{}'(...): expected 1 or 2 indices, got {}",
                                target,
                                idx.len()
                            )));
                        };
                        if res.is_err() {
                            return Err(VbaError::runtime(format!(
                                "'{}'(...): indices {:?} out of bounds",
                                target, idx
                            )));
                        }
                        Ok(ControlFlow::Normal)
                    }
                    _ => Err(VbaError::runtime(format!(
                        "'{}'(...): not an object or array",
                        target
                    ))),
                }
            }
            Stmt::MemberAssign {
                object,
                member,
                value,
                is_set,
            } => {
                // `d.Item(key) = v` — Dictionary запис по ключ.
                //
                // ⚠️ ВАЖНО: `member_parts` в парсера ИЗХВЪРЛЯ аргументите
                // (`MemberCall { target: Var("d"), member: "Item", args }`
                // → `(Var("d"), "Item")`), затова тук виждаме само `Item`
                // без ключа. Преди това записваше свойство literally
                // наречено `Item`, т.е. `d.Item("Key") = 9` беше **тих no-op**
                // (`d("Key")` оставаше 1). Виж `_FIXED.md`, бъг 60.
                if let Expr::MemberCall {
                    target,
                    member: m,
                    args,
                } = &object
                {
                    if m.eq_ignore_ascii_case("item") && !args.is_empty() {
                        let obj_val = self.eval(target)?;
                        if let VbaValue::Object(id) = obj_val {
                            if self.objects[id].dict_entries.is_some() {
                                let mut key_vals = Vec::new();
                                for a in args {
                                    key_vals.push(self.eval(a)?);
                                }
                                let v = self.eval(value)?;
                                // Пишем директно в `dict_entries` — същата
                                // карта, която `d(k)` чете. Ключът е `VbaValue`
                                // (може да е низ или число).
                                let key = key_vals
                                    .first()
                                    .cloned()
                                    .unwrap_or(VbaValue::Str(String::new()));
                                if let Some(d) = self.objects[id].dict_entries.as_mut() {
                                    if let Some(e) =
                                        d.iter_mut().find(|(k, _)| k.as_string() == key.as_string())
                                    {
                                        e.1 = v;
                                    } else {
                                        d.push((key, v));
                                    }
                                }
                                return Ok(ControlFlow::Normal);
                            }
                        }
                    }
                }
                let obj_val = self.eval(object)?;
                let v = self.eval(value)?;
                match obj_val {
                    VbaValue::Object(id) if self.objects[id].excel.is_some() => {
                        // `Range("A1").Value = 5`
                        let xref = self.objects[id].excel.clone().unwrap();
                        let m = member.to_lowercase();
                        if m == "value" || m == "value2" {
                            crate::excel::glue::write_range_value(&mut self.excel, &xref, v)?;
                        } else {
                            return Err(VbaError::runtime(format!(
                                "Excel: '{}' is not writable (only .Value)",
                                member
                            )));
                        }
                    }
                    VbaValue::Object(id) if self.is_class_instance(id) => {
                        self.set_property(id, member, v, *is_set)?;
                    }
                    // `With`-обекти и вградени: директен запис в props.
                    VbaValue::Object(id) => {
                        self.objects[id].set(member, v);
                    }
                    other => {
                        return Err(VbaError::runtime(format!(
                            "{} = ...: left side is not an object ({})",
                            member,
                            other.type_name()
                        )))
                    }
                }
                Ok(ControlFlow::Normal)
            }
            Stmt::CallStmt { name, args, .. } => {
                // `Err.Clear` / `Err.Raise` — вградени, не член на обект
                if is_err_member(name) {
                    let vals = self.eval_args(args)?;
                    self.invoke(name, &vals)?;
                    return Ok(ControlFlow::Normal);
                }
                // `obj.Method(args)` — member call (Dictionary, With, etc.)
                if let Some(dot) = name.find('.') {
                    let obj_name = &name[..dot];
                    let member = &name[dot + 1..];
                    let obj_val = self.eval(&Expr::Var(obj_name.to_string()))?;
                    let vals = self.eval_args(args)?;
                    self.member_call(&obj_val, member, &vals)?;
                } else {
                    // ПРЕЗ AST: така `ByRef` аргументите се подават по референция.
                    self.call_with_ast(name, args)?;
                }
                Ok(ControlFlow::Normal)
            }
            // `Debug.Print` — `trailing` казва дали statement-ът завършва с `;`.
            //
            // VBA: `Print "x";` НЕ слага нов ред, затова следващият `Print`
            // продължава на СЪЩИЯ ред (`xy`).
            //
            // Реализация: `pending` е „текущият отворен ред“. Всеки `Print`
            // добавя към него; ако НЯМА `;` в края — редът се затваря (отива в
            // `lines`) и `pending` се изчиства.
            Stmt::DebugPrint { parts, trailing } => {
                let mut text = String::new();
                for p in parts {
                    text.push_str(&self.print_value(p)?);
                }
                let mut out = self.output.borrow_mut();
                out.pending.push_str(&text);
                if !*trailing {
                    let done = std::mem::take(&mut out.pending);
                    out.lines.push(done);
                }
                Ok(ControlFlow::Normal)
            }
            Stmt::DebugAssert { cond } => {
                let v = self.eval(cond)?.as_bool();
                if !v {
                    self.output
                        .borrow_mut()
                        .lines
                        .push("[Assertion failed]".to_string());
                }
                Ok(ControlFlow::Normal)
            }
            Stmt::If {
                branches,
                else_body,
                ..
            } => {
                for (cond, body) in branches {
                    if self.eval(cond)?.as_bool() {
                        return self.exec_block(body);
                    }
                }
                if let Some(eb) = else_body {
                    return self.exec_block(eb);
                }
                Ok(ControlFlow::Normal)
            }
            Stmt::For {
                var,
                start,
                end,
                step,
                body,
            } => {
                let s = self.eval(start)?.as_number().unwrap_or(0.0);
                let e = self.eval(end)?.as_number().unwrap_or(0.0);
                let st = match step {
                    Some(expr) => self.eval(expr)?.as_number().unwrap_or(1.0),
                    None => 1.0,
                };
                if st == 0.0 {
                    return Err(VbaError::runtime("For: Step cannot be 0"));
                }
                // ----------------------------------------------------------
                // Типът на брояча
                //
                // Преди тук ВИНАГИ се присвояваше `VbaValue::Float(i)`, значи
                // `Dim i As Long` се превръщаше в `Double` след първия
                // `For i = …`. Измерено:
                //
                //   Dim i As Long : i = 7 : Debug.Print TypeName(i)  ' Long
                //   For i = 1 To 1 : Next i
                //   Debug.Print TypeName(i)                          ' Double ❌
                //
                // Последицата не е козметична: функция, която проверява дали
                // аргументът е цяло число, получава `Double` и пада в
                // грешния клон. Точно така `Environ(i)` връщаше `""` в цикъл
                // и работеше извън него (виж `docs/ai/builtins/misc/environ.md`).
                //
                // Правилото: ако декларираният тип е Integer/Long/Byte,
                // броячът остава цяло число (както в VBA — той закръгля
                // началните/крайните стойности при Integer/Long брояч).
                // Иначе (Variant, Double, Single) — остава Float.
                // ----------------------------------------------------------
                let declared = self
                    .var_types
                    .get(&var.to_lowercase())
                    .map(|t| t.to_lowercase());
                let integral_counter = matches!(
                    declared.as_deref(),
                    Some("integer") | Some("long") | Some("byte") | Some("int")
                );
                let mut i = s;
                let mut iter = 0usize;
                while if st > 0.0 { i <= e } else { i >= e } {
                    let cur = if integral_counter {
                        VbaValue::Int(i as i64)
                    } else {
                        VbaValue::Float(i)
                    };
                    self.env.assign(var, cur);
                    match self.exec_block(body)? {
                        ControlFlow::ExitFor => break,
                        ControlFlow::ExitSub | ControlFlow::ExitFunction => {
                            return Ok(ControlFlow::ExitSub)
                        }
                        _ => {}
                    }
                    i += st;
                    iter += 1;
                    if iter > 1_000_000 {
                        return Err(VbaError::runtime("For: too many iterations"));
                    }
                }
                Ok(ControlFlow::Normal)
            }
            Stmt::ForEach {
                var,
                iterable,
                body,
            } => {
                let iter_val = self.eval(iterable)?;
                let items: Vec<VbaValue> = match &iter_val {
                    VbaValue::Array(arr) => arr.borrow().items.clone(),
                    VbaValue::Object(oid) => {
                        // Collection или Dictionary
                        if let Some(obj) = self.objects.get(*oid) {
                            if let Some(coll) = &obj.collection_entries {
                                coll.iter().map(|e| e.item.clone()).collect()
                            } else if let Some(dict) = &obj.dict_entries {
                                // В VBA For Each върху Dictionary обхожда ключовете
                                dict.iter().map(|(k, _)| k.clone()).collect()
                            } else {
                                return Err(VbaError::runtime(
                                    "For Each: object is not a Collection/Dictionary",
                                ));
                            }
                        } else {
                            return Err(VbaError::runtime("For Each: invalid object"));
                        }
                    }
                    VbaValue::Empty => Vec::new(),
                    other => {
                        return Err(VbaError::runtime(format!(
                            "For Each: '{}' is not a collection",
                            other.type_name()
                        )))
                    }
                };
                for item in items {
                    self.env.assign(var, item);
                    match self.exec_block(body)? {
                        ControlFlow::ExitFor => break,
                        ControlFlow::ExitSub | ControlFlow::ExitFunction => {
                            return Ok(ControlFlow::ExitSub)
                        }
                        _ => {}
                    }
                }
                Ok(ControlFlow::Normal)
            }
            Stmt::DoWhile {
                cond,
                body,
                until,
                post,
            } => {
                loop {
                    let c = self.eval(cond)?.as_bool();
                    let go = if *until { !c } else { c };
                    if !*post && !go {
                        break;
                    }
                    if *post && !go {
                        // дупка: при post-condition проверяваме след тялото
                    }
                    match self.exec_block(body)? {
                        ControlFlow::ExitDo => break,
                        ControlFlow::ExitSub | ControlFlow::ExitFunction => {
                            return Ok(ControlFlow::ExitSub)
                        }
                        _ => {}
                    }
                    if *post {
                        let c2 = self.eval(cond)?.as_bool();
                        let go2 = if *until { !c2 } else { c2 };
                        if !go2 {
                            break;
                        }
                    }
                }
                Ok(ControlFlow::Normal)
            }
            Stmt::While { cond, body } => {
                while self.eval(cond)?.as_bool() {
                    match self.exec_block(body)? {
                        ControlFlow::ExitDo => break,
                        ControlFlow::ExitSub | ControlFlow::ExitFunction => {
                            return Ok(ControlFlow::ExitSub)
                        }
                        _ => {}
                    }
                }
                Ok(ControlFlow::Normal)
            }
            Stmt::Exit { kind } => Ok(match kind.as_deref() {
                Some("For") => ControlFlow::ExitFor,
                Some("Do") => ControlFlow::ExitDo,
                Some("Sub") => ControlFlow::ExitSub,
                Some("Function") => ControlFlow::ExitFunction,
                // `Exit Property` — излиза от Property процедурата.
                Some("Property") => ControlFlow::ExitSub,
                _ => ControlFlow::Normal,
            }),
            Stmt::SelectCase { subject, arms } => {
                let sv = self.eval(subject)?;
                for arm in arms {
                    if self.match_case(&sv, &arm.clause)? {
                        return self.exec_block(&arm.body);
                    }
                }
                Ok(ControlFlow::Normal)
            }
            Stmt::With { target, body } => {
                // `With ws` — име на променлива; `With rs` — обект.
                if let Expr::Var(name) = target {
                    self.with_stack.push(name.clone());
                    let result = self.exec_block(body);
                    self.with_stack.pop();
                    return result;
                }
                // `With <израз>` — напр. `With Me.tbApparel` или
                // `With ws.Range("A1:B5")`. Изчисляваме го веднъж, слагаме
                // стойността в скрито име и работим с него.
                let value = self.eval(target)?;
                let hidden = format!("__with_obj_{}__", self.with_stack.len());
                self.with_stack.push(hidden.clone());
                self.env.assign(&hidden, value);
                let result = self.exec_block(body);
                self.with_stack.pop();
                result
            }
            Stmt::WithAssign { name, value } => {
                let target = self
                    .with_stack
                    .last()
                    .cloned()
                    .ok_or_else(|| VbaError::runtime(".name = value outside With"))?;
                let v = self.eval(value)?;
                self.settle_with_path(&target, &name, v)?;
                Ok(ControlFlow::Normal)
            }
            Stmt::WithMemberAssign { member, value } => {
                let target = self
                    .with_stack
                    .last()
                    .cloned()
                    .ok_or_else(|| VbaError::runtime(".name = value outside With"))?;
                let v = self.eval(value)?;
                self.settle_with_path(&target, member, v)?;
                Ok(ControlFlow::Normal)
            }
            // `.Range(..).EntireRow.Delete`, `.font.Bold` като statement —
            // израз върху With-target; стойността се игнорира. Обектният
            // модел е плейсхолдър, затова грешките не са фатални (както при
            // `Stmt::WithCall`).
            Stmt::WithExprStmt { member } => {
                if let Some(target) = self.with_stack.last().cloned() {
                    if self.is_op_path_relevant(&target, member) {
                        let _ = self.settle_with_path(&target, member, VbaValue::Empty);
                    }
                }
                Ok(ControlFlow::Normal)
            }
            Stmt::WithCall { name, args } => {
                let target = self
                    .with_stack
                    .last()
                    .cloned()
                    .ok_or_else(|| VbaError::runtime(".Method outside With"))?;
                let mut vals = Vec::new();
                for a in args {
                    vals.push(self.eval(a)?);
                }
                let obj_val = self.env.value(&target).unwrap_or(VbaValue::Empty);
                // ВАЖНО: грешките от `member_call` НЕ се поглъщат за реални
                // COM обекти (Dictionary/Collection). Преди тук `let _ =` ги
                // изяждаше и `.Add "k", "v"` МЪЛЧЕШЕ проваляше → `.Count` 0.
                // Плейсхолдърите (Excel/MSForms) остават „меки", за да не гърми
                // реален код, който вика недефиниран метод на форма.
                if matches!(obj_val, VbaValue::Object(_)) {
                    let tn = match &obj_val {
                        VbaValue::Object(id) => self.objects[*id].type_name.to_lowercase(),
                        _ => String::new(),
                    };
                    let is_real = matches!(tn.as_str(), "dictionary" | "collection" | "regexp");
                    if is_real {
                        self.member_call(&obj_val, name, &vals)?;
                    } else {
                        let _ = self.member_call(&obj_val, name, &vals);
                    }
                } else if matches!(obj_val, VbaValue::Empty) {
                    // Непознат обект от реален VBA (форма, recordset) → no-op.
                } else {
                    // Опит: target.Name(args) — съставно име
                    self.invoke(&format!("{}.{}", target, name), &vals)?;
                }
                Ok(ControlFlow::Normal)
            }
        }
    }
}

#[derive(Debug, Clone)]
pub enum ControlFlow {
    Normal,
    ExitFor,
    ExitDo,
    ExitSub,
    ExitFunction,
    /// `Resume` — рестартира statement-а, който е гръмнал.
    Resume,
    /// `Resume Next` — продължава следващия.
    ResumeNext,
    /// `GoTo <label>` — скок към label в текущата процедура.
    GoTo(String),
}

impl Interp {
    fn invoke(&mut self, name: &str, args: &[VbaValue]) -> VbaResult<VbaValue> {
        // ------------------------------------------------------------------
        // Файлови функции — имат нужда от `self.files`, затова не могат да
        // са в `builtins::REGISTRY` (чисти функции без състояние).
        //
        // Семантиката е измерена в реален Excel (ProbeFileIO.bas).
        // ------------------------------------------------------------------
        let lname = name.to_lowercase();
        // Типовите суфикси (`Input$`, `Mid$`, …) не променят коя функция
        // се вика — само върнатия тип. `builtins::lookup` ги маха, но
        // `invoke` сверява името директно, затова го правим и тук.
        let lname = lname
            .strip_suffix(['$', '%', '&', '@', '!', '#'])
            .unwrap_or(&lname)
            .to_string();
        match lname.as_str() {
            "freefile" => return Ok(VbaValue::Int(self.files.free_file())),
            "eof" => {
                let n = args.first().and_then(|v| v.as_int()).unwrap_or(0);
                return Ok(VbaValue::Bool(self.files.eof(n)?));
            }
            "lof" => {
                let n = args.first().and_then(|v| v.as_int()).unwrap_or(0);
                return Ok(VbaValue::Int(self.files.lof(n)?));
            }
            "loc" => {
                let n = args.first().and_then(|v| v.as_int()).unwrap_or(0);
                return Ok(VbaValue::Int(self.files.loc(n)?));
            }
            "dir" => {
                // `Dir(path)` започва ново търсене; `Dir` без аргумент (или с
                // празен низ) продължава текущото. Празен низ се третира като
                // „без аргумент“, защото `Dir("")` в Excel също продължава.
                let pat = args
                    .first()
                    .map(|v| v.as_string())
                    .filter(|s| !s.is_empty());
                return Ok(VbaValue::Str(self.files.dir(pat.as_deref())?));
            }
            "filelen" => {
                let p = args.first().map(|v| v.as_string()).unwrap_or_default();
                return Ok(VbaValue::Int(self.files.file_len(&p)?));
            }
            // ------------------------------------------------------------
            // `Input$(n, [#]f)` / `Input(n, [#]f)` — чете n знака.
            //
            // Каноничното четене на цял файл (CSV) в един низ:
            //   txt = Input$(LOF(f), f)
            // Преди липсваше → `unknown procedure: Input$`.
            //
            // Позицията е след прочетеното; `n` по-голямо от остатъка дава
            // остатъка (без грешка) — каквото прави Excel за текстови файлове.
            // Вторият аргумент може да е `#5` или `5` (парсерът дава число).
            // ------------------------------------------------------------
            "input" => {
                let n = args.first().and_then(|v| v.as_int()).unwrap_or(0);
                let f = args.get(1).and_then(|v| v.as_int()).unwrap_or(-1);
                let s = self.files.input_chars(n, f)?;
                return Ok(VbaValue::Str(s));
            }
            "kill" => {
                let p = args.first().map(|v| v.as_string()).unwrap_or_default();
                self.files.kill(&p)?;
                return Ok(VbaValue::Empty);
            }
            "filecopy" => {
                let src = args.first().map(|v| v.as_string()).unwrap_or_default();
                let dst = args.get(1).map(|v| v.as_string()).unwrap_or_default();
                self.files.file_copy(&src, &dst)?;
                return Ok(VbaValue::Empty);
            }
            "mkdir" => {
                let p = args.first().map(|v| v.as_string()).unwrap_or_default();
                self.files.mk_dir(&p)?;
                return Ok(VbaValue::Empty);
            }
            "rmdir" => {
                let p = args.first().map(|v| v.as_string()).unwrap_or_default();
                self.files.rm_dir(&p)?;
                return Ok(VbaValue::Empty);
            }
            // ------------------------------------------------------------
            // `Environ("TEMP")` — критично за пътища (реален код го ползва).
            //
            // Sandbox: връщаме само ПРОМЕНЛИВИ, но `TEMP`/`TMP` са
            // пренасочени към пясъчника, за да не пише VBA код в
            // потребителската папка. Това е умишлено отклонение от Excel
            // (документирано в HANDOVER).
            // ------------------------------------------------------------
            // ------------------------------------------------------------
            // `Environ({ envstring | number })` — променлива на средата.
            //
            // learn.microsoft.com (Environ function):
            //   * `Environ("NAME")` → стойността; липсваща → `""`;
            //   * `Environ(n)` → **целият ред `"NAME=value"`** от таблицата
            //     на позиция `n` (1-based); няма такава → `""`.
            //
            // Втората форма липсваше: `Environ(1)` даваше `""`, значи
            // цикълът от примерa на Microsoft
            // (`If Left(Environ(i), 5) = "PATH=" Then`) не работеше.
            // ------------------------------------------------------------
            "environ" => {
                // `Environ(n)` — числов аргумент. Microsoft: „The number
                // argument can be any numeric expression, but is **rounded to a
                // whole number** before it is evaluated.“ Затова приемаме и
                // `Double` (напр. брояч от `For`, който не е деклариран като
                // Integer/Long), и го закръгляваме.
                //
                // `VbaValue::Str` НЕ минава оттук дори да съдържа цифри —
                // правилно: `Environ("1")` е име на променлива, не номер.
                if let Some(n) = args.first().and_then(|v| v.as_number()) {
                    let val = self.files.environ_at(n.round() as i64);
                    return Ok(VbaValue::Str(val));
                }
                let name = args.first().map(|v| v.as_string()).unwrap_or_default();
                let val = self.files.environ(&name);
                return Ok(VbaValue::Str(val));
            }
            // ------------------------------------------------------------
            // `CurDir` — текущата директория.
            //
            // Ограничен режим: винаги пясъчникът (`ChDir` е no-op).
            // Свободен режим: това, което `ChDir` е задал, както в Excel.
            // ------------------------------------------------------------
            "curdir" => {
                let p = self.files.cur_dir().to_string_lossy().to_string();
                return Ok(VbaValue::Str(p));
            }
            // ------------------------------------------------------------
            // `FileDateTime(path)` — дата/час на последна промяна.
            // ------------------------------------------------------------
            "filedatetime" => {
                let p = args.first().map(|v| v.as_string()).unwrap_or_default();
                let serial = self.files.file_datetime(&p)?;
                return Ok(VbaValue::Date(serial));
            }
            // ------------------------------------------------------------
            // `GetAttr(path)` — атрибути: 32 (vbArchive) за файл, 16
            // (vbDirectory) за директория, +1 ако е read-only.
            // ------------------------------------------------------------
            "getattr" => {
                let p = args.first().map(|v| v.as_string()).unwrap_or_default();
                let a = self.files.get_attr(&p)?;
                return Ok(VbaValue::Int(a));
            }
            // ------------------------------------------------------------
            // `Shell(cmd [, windowstyle])` — стартира програма.
            //
            // Excel семантика (learn.microsoft.com, Shell function):
            //   * връща **Variant (Double)** — Task ID при успех;
            //   * НЕ чака — асинхронен е;
            //   * **при неуспех хвърля грешка** (не връща 0):
            //     „If the Shell function can't start the named program,
            //      an error occurs.“
            //
            // Емулатор:
            //   * изключен по подразбиране (`--allow-shell`). Забранен →
            //     връща `0` **тихо**, за да не чупи код, който само
            //     проверява `If Shell(x) > 0 Then`. Това е умишлено
            //     отклонение: тук „неуспех“ е „изключено“, не грешка.
            //   * Task ID = PID (виж `shell.rs`);
            //   * `windowstyle` се приема и игнорира (конзолно приложение).
            //   * стойността е `Float`, както в Excel — `TypeName` дава
            //     `Double`, `VarType` дава 5.
            // ------------------------------------------------------------
            "shell" => {
                let cmd = args.first().map(|v| v.as_string()).unwrap_or_default();
                if cmd.trim().is_empty() || !self.allow_shell {
                    // Тиха нула, не грешка: `If Shell(x) = 0 Then` е често
                    // срещан идиом и не бива да чупи тестван модул.
                    return Ok(VbaValue::Float(0.0));
                }
                let pid = crate::shell::run_async(&cmd, Some(self.files.cur_dir()))?;
                // Excel: Variant (Double). `VbaValue::Int` би дало Long.
                return Ok(VbaValue::Float(pid as f64));
            }
            // ------------------------------------------------------------
            // `ShellWait(cmd)` — като `Shell`, но чака.
            //
            // Не е функция на VBA. Добавена е, защото асинхронният `Shell` в
            // конзола дава състезание: следващият ред се изпълнява, преди
            // програмата да е свършила. Ненулев exit код → `Err 5`.
            // ------------------------------------------------------------
            "shellwait" => {
                let cmd = args.first().map(|v| v.as_string()).unwrap_or_default();
                if cmd.trim().is_empty() {
                    return Ok(VbaValue::Int(0));
                }
                if !self.allow_shell {
                    return Ok(VbaValue::Int(0));
                }
                let code = crate::shell::run_wait(&cmd, Some(self.files.cur_dir()))?;
                return Ok(VbaValue::Int(code));
            }
            // ------------------------------------------------------------
            // `ChDir` — смяна на текущата директория.
            //
            // Ограничен режим: no-op (всичко е в пясъчника; смяната би
            // позволила изход от него). Свободен режим: работи като в
            // Excel — несъществуваща директория → `Err 76`.
            // ------------------------------------------------------------
            "chdir" => {
                let p = args.first().map(|v| v.as_string()).unwrap_or_default();
                self.files.ch_dir(&p)?;
                return Ok(VbaValue::Empty);
            }
            // ------------------------------------------------------------
            // `SetAttr path, attributes` — задава атрибути на файл.
            //
            // Преди беше твърдо `Ok(Empty)` — _тих no-op_. Измерено: след
            // `SetAttr ro, vbReadOnly` `GetAttr(ro)` даваше 32, а Excel
            // дава 33. Поддържаме само `vbReadOnly` (единственият бит, който
            // `std::fs::Permissions` дава портативно); останалите се
            // игнорират. Виж `files::set_attr`.
            // ------------------------------------------------------------
            "setattr" => {
                let p = args.first().map(|v| v.as_string()).unwrap_or_default();
                let a = args.get(1).and_then(|v| v.as_int()).unwrap_or(0);
                self.files.set_attr(&p, a)?;
                return Ok(VbaValue::Empty);
            }
            _ => {}
        }

        // Специален случай: `Err.Clear`
        if name.eq_ignore_ascii_case("Err.Clear") || name.eq_ignore_ascii_case("Err.Raise") {
            if name.eq_ignore_ascii_case("Err.Clear") {
                self.err_value = None;
                return Ok(VbaValue::Empty);
            }
            // `Err.Raise number, [source], [description]`
            // Проверено срещу реален Excel (tests/excel_live/ProbeErr.bas):
            //   Err.Raise 5000, "MySource", "My custom message"
            //     → Number=5000, Source="MySource", Description="My custom message"
            //   Err.Raise 4321  (без source/description)
            //     → Source="VBAProject", Description="Application-defined or
            //       object-defined error"
            let num = args.first().and_then(|v| v.as_int()).unwrap_or(1);
            // Source: ако е пропуснат или празен → "VBAProject" (както Excel).
            let src = args
                .get(1)
                .map(|v| v.as_string())
                .filter(|s| !s.is_empty())
                .unwrap_or_else(|| "VBAProject".to_string());
            // Description: ако е пропуснат → стандартният текст на Excel.
            let desc = args
                .get(2)
                .map(|v| v.as_string())
                .filter(|s| !s.is_empty())
                .unwrap_or_else(|| "Application-defined or object-defined error".to_string());
            // Вътрешен формат: `Err#<num>|<source>|<description>`
            // (и трите се разчитат от `err_to_number` / `err_description` /
            //  `err_source` — виж долу).
            return Err(VbaError::runtime(format!("Err#{}|{}|{}", num, src, desc)));
        }
        // `MsgBox` / `InputBox` пишат в изхода (в тест няма диалог).
        //
        // ## Защо `MsgBox` не връща винаги `vbOK`
        //
        // learn.microsoft.com (MsgBox function): връща `Integer` от
        // `VbMsgBoxResult` — `vbOK`=1, `vbCancel`=2, `vbAbort`=3,
        // `vbRetry`=4, `vbIgnore`=5, `vbYes`=6, `vbNo`=7.
        //
        // Преди тук винаги се връщаше `1`, значи
        // `If MsgBox("…", vbYesNo) = vbYes Then` беше **винаги False**
        // и целият „да/не“ клон на макроса се пропускаше тихо.
        //
        // Диалог няма кой да натисне, затова връщаме **първия** бутон от
        // искания набор — това е и подразбиращият се бутон на повечето
        // диалози. Кодът по-долу е изведен от `buttons` по групите на
        // Microsoft (0-5 = бутони, 16/32/48/64 = икона, 256/512/768 =
        // default, 4096 = модалност), затова иконата и default-ът не
        // влияят на резултата.
        if name.eq_ignore_ascii_case("MsgBox") {
            let text = args.first().map(|v| v.as_string()).unwrap_or_default();
            let buttons = args.get(1).and_then(|v| v.as_int()).unwrap_or(0);
            self.output
                .borrow_mut()
                .lines
                .push(format!("[MsgBox] {}", text));
            return Ok(VbaValue::Int(msgbox_first_button(buttons)));
        }
        if name.eq_ignore_ascii_case("InputBox") {
            let text = args.first().map(|v| v.as_string()).unwrap_or_default();
            self.output
                .borrow_mut()
                .lines
                .push(format!("[InputBox] {}", text));
            // Microsoft: „If the user chooses Cancel, the function returns a
            // zero-length string ("")." — тук винаги е „Cancel“, защото
            // никой не пише в полето. Затова `""` (не `Null`).
            return Ok(VbaValue::Str(String::new()));
        }
        // `CreateObject("Scripting.Dictionary")` и др. — регистър в `objects.rs`.
        if name.eq_ignore_ascii_case("CreateObject") {
            let prog_id = args
                .first()
                .map(|v| v.as_string())
                .unwrap_or_default()
                .to_lowercase();
            let obj = match objects::create_com_object(&prog_id) {
                Some(o) => o,
                None => {
                    return Err(VbaError::runtime(format!(
                        "CreateObject: unsupported ProgID '{}'",
                        prog_id
                    )))
                }
            };
            let id = self.objects.len();
            self.objects.push(obj);
            return Ok(VbaValue::Object(id));
        }

        if self.procedures.contains(name) {
            return self.call(name, args);
        }
        // `TypeName(obj)` за инстанция на потребителски клас → името на класа.
        if name.eq_ignore_ascii_case("TypeName") {
            if let Some(VbaValue::Object(id)) = args.first() {
                if let Some(cn) = self.objects.get(*id).and_then(|o| o.class_name.clone()) {
                    return Ok(VbaValue::Str(cn));
                }
                // UDT instance → името на типа (`Point`)
                if let Some(un) = self.objects.get(*id).and_then(|o| o.udt_name.clone()) {
                    return Ok(VbaValue::Str(un));
                }
            }
            if let Some(first) = args.first() {
                if matches!(first, VbaValue::Nothing) {
                    return Ok(VbaValue::Str("Nothing".to_string()));
                }
            }
        }
        // `TypeName(s)` / `VarType(s)` за променлива, декларирана `As Single`.
        //
        // Защо е нужно: `builtin` вижда само СТОЙНОСТТА, а тя е `Float(f64)`.
        // `Dim s As Single` обаче кара Excel да отговори `"Single"` / 4 —
        // декларираният тип печели пред представянето. Затова само тук, където
        // интерпретаторът вижда името (`var_types`), подменяме отговора.
        //
        // Важи само когато аргументът Е име на декларирана променлива —
        // `TypeName(CSng(1.5))` продължава да е `"Double"` (вж. `csng.md`).
        // Sibling метод вътре в клас: `Foo 1` / `x = Foo(1)`.
        if let Some(class_name) = self.class_stack.last().cloned() {
            let qualified = format!("{}.{}", class_name, name);
            if self.procedures.contains(&qualified) {
                let me = self.env.value("me");
                if let Some(me) = me {
                    return self.call_method(&me, name, args);
                }
            }
        }
        if let Some(f) = builtins::lookup(name) {
            return f(args);
        }
        // Excel конструктори — ползват заредения workbook (виж excel::glue).
        if !self.excel.is_empty() {
            let lname = name.to_lowercase();
            let obj = match lname.as_str() {
                "range" => Some(crate::excel::glue::make_range(&self.excel, args)?),
                "cells" => Some(crate::excel::glue::make_cells(&self.excel, args)?),
                "worksheets" | "sheets" => {
                    Some(crate::excel::glue::make_worksheet(&self.excel, args)?)
                }
                _ => None,
            };
            if let Some(obj) = obj {
                let id = self.objects.len();
                self.objects.push(obj);
                return Ok(VbaValue::Object(id));
            }
        }

        if let Some(ctor) = objects::lookup_ctor(name) {
            let obj = ctor(args)?;
            let id = self.objects.len();
            self.objects.push(obj);
            return Ok(VbaValue::Object(id));
        }
        if let Some(fac) = objects::lookup_global(name) {
            let obj = fac();
            let id = self.objects.len();
            self.objects.push(obj);
            return Ok(VbaValue::Object(id));
        }
        Err(VbaError::runtime(format!(
            "unknown procedure/function/object: {}",
            name
        )))
    }

    fn eval(&mut self, expr: &Expr) -> VbaResult<VbaValue> {
        match expr {
            Expr::Int(n) => Ok(VbaValue::Int(*n)),
            Expr::Float(f) => Ok(VbaValue::Float(*f)),
            Expr::Str(s) => Ok(VbaValue::Str(s.clone())),
            Expr::Bool(b) => Ok(VbaValue::Bool(*b)),
            Expr::Empty => Ok(VbaValue::Empty),
            // Изрично подадено `Empty` (`Foo Empty, 0`) — същата стойност;
            // разликата е само за lint L13 (T212 R22).
            Expr::ExplicitEmpty => Ok(VbaValue::Empty),
            Expr::Null => Ok(VbaValue::Null),
            Expr::Nothing => Ok(VbaValue::Nothing),
            // `Name:=value` — името е за линтера (L13 гледа позицията на
            // параметъра) и за бъдеща поддръжка на named обвързване. За
            // интерпретатора стойността е това, което е, затова тук просто се
            // оценява вътрешният израз — поведението е като преди, когато
            // парсерът изхвърляше `Name:=`.
            Expr::Named { value, .. } => self.eval(value),
            Expr::Me => {
                // `Me` е дефиниран в scope-а на метода като обект-референция.
                self.env
                    .value("me")
                    .ok_or_else(|| VbaError::runtime("Me: used outside a class method"))
            }
            Expr::NewObject { type_name } => {
                // Първо: потребителски клас.
                if self.classes.contains_key(&type_name.to_lowercase()) {
                    return self.new_class_instance(type_name);
                }
                let lname = type_name.to_lowercase();
                let obj = match lname.as_str() {
                    "collection" => VbaObject::new_collection(),
                    "dictionary" | "scripting.dictionary" => VbaObject::new_dictionary(),
                    other => {
                        return Err(VbaError::runtime(format!(
                            "New {}: unsupported type (expected Collection/Dictionary)",
                            other
                        )))
                    }
                };
                let id = self.objects.len();
                self.objects.push(obj);
                Ok(VbaValue::Object(id))
            }
            Expr::Paren(e) => self.eval(e),
            Expr::DateLit(serial) => Ok(VbaValue::Date(*serial)),
            Expr::Var(name) => {
                // `Dim b As New CostBook` — обектът се създава при ПЪРВИЯ
                // достъп (lazy, както в Excel), а не при `Dim`.
                if self.autonew.contains_key(&name.to_lowercase()) {
                    self.autonew(name)?;
                }
                if let Some(v) = self.env.value(name) {
                    return Ok(v);
                }
                // ------------------------------------------------------------------
                // Модулно `Public Property Get Name()` — чете се като `Name`.
                //
                // В модул (не в клас) `Property Get Total` + `Property Let Total`
                // е едно свойство с два достъпа (B13). Четенето минава през
                // този път: `Debug.Print Total` → `Total::get`.
                // ------------------------------------------------------------------
                if let Some(proc) = self.procedures.get(&format!("{}::get", name)).cloned() {
                    if !proc.def.params.is_empty() {
                        return Err(VbaError::runtime(format!(
                            "module property `{}` needs an argument - use `{}(...)`",
                            name, name
                        )));
                    }
                    return self.call_def(&proc.def, &[]);
                }
                // `.name` в `With` блок: разрешаваме спрямо `with_stack`.
                // (`Debug.Print .recordCount`, `Len(.Text)`)
                if let Some(rel) = name.strip_prefix('.') {
                    return Ok(self.eval_with_member(rel).unwrap_or(VbaValue::Empty));
                }
                // ------------------------------------------------------------------
                // `Err` като ОБЕКТ с default свойство `Number`.
                //
                // VBA: `Err` е обект, чието default свойство е `Number`. Затова
                // `Err = 0` / `If Err Then` работят и четат `Err.Number`.
                //
                // БЕЗ това `Err = 0` даваше `True` дори при грешка, защото
                // гол `Err` се оценяваше като `Empty`, а `Empty = 0` е `True`.
                // Това чупеше реален код (`fnArrIs2d` в modFunctions.bas:
                // `fnArrIs2d = Err = 0`).
                //
                // `Err.Clear`/`Err.Raise` минават през `invoke`, не тук.
                // ------------------------------------------------------------------
                if name.eq_ignore_ascii_case("Err") {
                    let num = self
                        .err_value
                        .as_ref()
                        .map(|e| err_to_number(&e.message))
                        .unwrap_or(0);
                    return Ok(VbaValue::Int(num));
                }
                // Глобални VBA константи: `vbNewLine`, `xlUp`, `vbNullString`…
                if let Some(v) = builtins::lookup_constant(name) {
                    return Ok(v);
                }
                // Enum стойности (`Red`, `Color.Red`) — регистрирани при `load`.
                if let Some(v) = self.consts.get(&name.to_lowercase()) {
                    return Ok(v.clone());
                }
                if let Some(fac) = objects::lookup_global(name) {
                    let obj = fac();
                    let id = self.objects.len();
                    self.objects.push(obj);
                    return Ok(VbaValue::Object(id));
                }
                // Вградена функция БЕЗ скоби: `x = Rnd` / `x = Now` / `x = Timer`.
                // VBA позволява да се вика така, когато няма аргументи.
                //
                // Без това `x = Rnd` даваше `Empty` (неизвестна променлива),
                // докато `x = Rnd()` работеше — объркващо и трудно за откриване.
                // Викаме само ако builtin-ът е регистриран; ако иска аргументи,
                // `invoke` ще върне грешка, което е правилното поведение.
                if builtins::is_builtin(name) {
                    return self.invoke(name, &[]);
                }
                Ok(VbaValue::Empty)
            }
            Expr::Member { target, member } => {
                // `.a.b` в `With` блок — `target` е `Var(".a")`.
                if let Expr::Var(name) = target.as_ref() {
                    if name.starts_with('.') {
                        let base = self.eval(target)?;
                        return Ok(self.member_get(&base, member).unwrap_or(VbaValue::Empty));
                    }
                }
                // `EnumName.Member` (`Color.Red`) — глобална константа, не обект.
                // Проверява се ПРЕДИ eval(target), защото `Color` не е променлива.
                if let Expr::Var(name) = target.as_ref() {
                    let qualified = format!("{}.{}", name, member).to_lowercase();
                    if let Some(v) = self.consts.get(&qualified) {
                        return Ok(v.clone());
                    }
                }
                // Специален случай: `Err.Number`, `Err.Description`
                if let Expr::Var(name) = target.as_ref() {
                    if name.eq_ignore_ascii_case("Err") {
                        let m = member.to_lowercase();
                        // VBA: `Err.Number` е 0 след `Err.Clear` (и преди грешка).
                        if m == "number" && self.err_value.is_none() {
                            return Ok(VbaValue::Int(0));
                        }
                        let err_text = self
                            .err_value
                            .as_ref()
                            .map(|e| e.message.clone())
                            .unwrap_or_default();
                        return match m.as_str() {
                            "number" => Ok(VbaValue::Int(err_to_number(&err_text))),
                            "description" => Ok(VbaValue::Str(err_description(&err_text))),
                            "source" => Ok(VbaValue::Str(err_source(&err_text))),
                            _ => Err(VbaError::runtime(format!(
                                "Err: unsupported property '{}'",
                                member
                            ))),
                        };
                    }
                }
                let obj_val = self.eval(target)?;
                self.member_get(&obj_val, member)
            }
            Expr::Index { target, index } => {
                let obj = self.eval(target)?;
                // ВАЖНО: ключът НЕ е задължително число! `d("id")` на
                // Dictionary подава НИЗ. Преди тук се правеше `as_int()` и
                // стрингът ставаше `0` → всички низови ключове се губеха
                // (`result("data")("id")` връщаше Empty).
                let mut keys = Vec::with_capacity(index.len());
                for e in index {
                    keys.push(self.eval(e)?);
                }
                self.index_value(obj, &keys)
            }
            Expr::MemberCall {
                target,
                member,
                args,
            } => {
                let obj_val = self.eval(target)?;
                let mut vals = Vec::new();
                for a in args {
                    vals.push(self.eval(a)?);
                }
                // `.Fields.Count` / `.Cells(1, 1)` / `.Item("k")` в `With` —
                // ЧЛЕНЪТ (member) се вика върху `With`-target-а, а не върху
                // стойността на `.name`.
                //
                // ВАЖНО: преди тук `self.eval(target)` резолвваше `.Item` като
                // СВОЙСТВО (връщаше стойността на ключа) и после викаше
                // `Item(...)` върху нея → `indexing a value that is not an
                // array/object`. Затова при водеща точка взимаме target-а от
                // `with_stack` директно.
                if matches!(target.as_ref(), Expr::Var(n) if n.starts_with('.')) {
                    let base = self
                        .with_stack
                        .last()
                        .and_then(|t| self.env.value(t))
                        .unwrap_or(VbaValue::Empty);
                    return Ok(self
                        .member_call(&base, member, &vals)
                        .unwrap_or(VbaValue::Empty));
                }
                self.member_call(&obj_val, member, &vals)
            }
            Expr::Call { name, args } => {
                // `ByRef`: когато не е `obj.Method` и не е builtin, аргументите
                // се подават през AST-а (`call_with_ast`), за да може
                // процедурата да приеме променлива по референция.
                let mut vals = Vec::new();
                for a in args {
                    vals.push(self.eval(a)?);
                }
                // `Err.Clear` / `Err.Raise` — вградени, не член на обект
                if is_err_member(name) {
                    return self.invoke(name, &vals);
                }
                if let Some(dot_pos) = name.find('.') {
                    let obj_name = &name[..dot_pos];
                    let member = &name[dot_pos + 1..];
                    // Първо опит: obj като променлива; ако не — глобал
                    let obj_val = self.eval(&Expr::Var(obj_name.to_string()))?;
                    return self.member_call(&obj_val, member, &vals);
                }
                // `TypeName(s)` / `VarType(s)` за променлива, декларирана `As Single`.
                //
                // Защо тук и защо е нужно: builtin вижда само СТОЙНОСТТА
                // (`Float(f64)`), а Excel отговаря по **декларирания тип**:
                // `Dim s As Single` → `TypeName(s)` = `"Single"`, `VarType(s)` = 4.
                // Само тук AST-ът още пази името на аргумента, затова проверката
                // е в `Expr::Call`, не в `invoke`.
                //
                // `TypeName(CSng(1.5))` остава `"Double"` — аргументът не е име,
                // а извикване (вж. `builtins/math/csng.md`).
                if let Some(kind) = single_type_query(name, args, &self.var_types) {
                    return Ok(kind);
                }
                // ------------------------------------------------------------------
                // Модулно `Public Property Get Name(...)` — чете се като `Name(...)`.
                //
                // В модул `Property Get usrMeas(usrId As Long, Optional ...)` се
                // вика като `usrMeas(7)` (реален код — виж
                // `tests/parser_features.rs::optional_param_with_default_value`).
                // ------------------------------------------------------------------
                let getter = format!("{}::get", name);
                if self.procedures.contains(&getter) {
                    return self.call_with_ast(&getter, args);
                }
                // ------------------------------------------------------------------
                // **Локална променлива ЗАСЕНЧВА едноименна процедура** (R28).
                // ------------------------------------------------------------------
                //
                // Измерено от T212 (2026-12-25): `Dim hdr As Variant` в модул A и
                // `Public Function Hdr()` в модул B → `hdr(0)` връщаше резултата
                // на `Hdr()`, не елемента на масива (тих, ГРЕШЕН резултат:
                // `ColCount=1` вместо 27).
                //
                // В VBA локалната променлива е по-близко име от процедура в друг
                // модул, значи печели. Затова масивът/обектът се проверява ПРЕДИ
                // `self.procedures` — но само когато в обхвата има променлива с
                // това име; иначе `Foo(1)` остава извикване на `Foo`.
                if self.env.value(name).is_some() {
                    // (a) Масив → индексиране.
                    if let Some(VbaValue::Array(arr)) = self.env.value(name) {
                        let data = arr.borrow();
                        let got = if vals.len() == 1 {
                            let idx = vals[0].as_int().unwrap_or(0);
                            data.get(idx).cloned()
                        } else if vals.len() == 2 {
                            let i = vals[0].as_int().unwrap_or(0);
                            let j = vals[1].as_int().unwrap_or(0);
                            data.get2(i, j).cloned()
                        } else {
                            return Err(VbaError::runtime(format!(
                                "{}(...): expected 1 or 2 indices, got {}",
                                name,
                                vals.len()
                            )));
                        };
                        match got {
                            Some(v) => return Ok(v),
                            None => {
                                let dims: Vec<String> = (0..data.ndims as usize)
                                    .map(|k| {
                                        let (l, u) = data.dims[k];
                                        format!("{}..{}", l, u)
                                    })
                                    .collect();
                                let idxs: Vec<String> =
                                    vals.iter().map(|v| v.as_string()).collect();
                                return Err(VbaError::runtime(format!(
                                    "{}({}): index out of bounds ({})",
                                    name,
                                    idxs.join(", "),
                                    dims.join(", ")
                                )));
                            }
                        }
                    }
                    // (b) Обект (Collection / Dictionary) → `obj(i)` е `obj.Item(i)`.
                    // VBA позволява `coll(1)` като shorthand за `coll.Item(1)`.
                    if let Some(VbaValue::Object(id)) = self.env.value(name) {
                        let t = self
                            .objects
                            .get(id)
                            .map(|o| o.type_name.to_lowercase())
                            .unwrap_or_default();
                        if t == "collection" {
                            return self.collection_call(id, "item", &vals);
                        }
                        if t == "dictionary" {
                            return self.dictionary_call(id, "item", &vals);
                        }
                    }
                }
                // 1) Потребителска процедура — през AST, за да работят `ByRef`.
                if self.procedures.contains(name) {
                    return self.call_with_ast(name, args);
                }
                // 2) Builtin
                if builtins::is_builtin(name) {
                    return self.invoke(name, &vals);
                }
                // 4) Всичко останало
                self.invoke(name, &vals)
            }
            Expr::Unary { op, operand } => {
                let v = self.eval(operand)?;
                match op {
                    UnOp::Neg => {
                        // **Запазва типа.** `-1` в VBA е `Integer`/`Long`, не
                        // `Double`: `TypeName(-1)` дава `Integer`, а `-1 And 255`
                        // работеше като битово число. Старото `Float(-n)` правеше
                        // `-1` Double и `Not -1` след това падаше в Bool клона.
                        match v {
                            VbaValue::Int(i) => Ok(VbaValue::Int(-i)),
                            VbaValue::Float(f) => Ok(VbaValue::Float(-f)),
                            _ => {
                                let n = v.as_number().ok_or_else(|| {
                                    VbaError::runtime("unary minus on a non-number")
                                })?;
                                // Цяла стойност → Int (VBA никога не прави
                                // Double от `-1`); дробна → Float.
                                if n.fract() == 0.0 && n.abs() <= 9e15 {
                                    Ok(VbaValue::Int(n as i64))
                                } else {
                                    Ok(VbaValue::Float(-n))
                                }
                            }
                        }
                    }
                    UnOp::Not => {
                        // **Битово върху числа, логическо върху Bool** — точно
                        // както `And`/`Or`/`Xor` и както documentation-ът на
                        // Microsoft: `Not 10` → -11, `Not -1` → 0, `Not True` → False.
                        //
                        // Старият код ползваше `as_bool()` за всичко извън
                        // Int/Bool, значи `Not -1` (който се парсва като Float)
                        // даваше `False` вместо `0`.
                        match v {
                            VbaValue::Bool(b) => Ok(VbaValue::Bool(!b)),
                            VbaValue::Int(i) => Ok(VbaValue::Int(!i)),
                            VbaValue::Float(f) if f.fract() == 0.0 => {
                                Ok(VbaValue::Int(!(f as i64)))
                            }
                            // Нецяло число → Err 13 (Type mismatch), както Excel.
                            VbaValue::Float(_) => Err(VbaError::runtime(
                                "Err#13|VBAProject|Not on a non-integer number",
                            )),
                            // Нечислови (Empty/Nothing/Null) → логическа
                            // семантика, както преди.
                            other => Ok(VbaValue::Bool(!other.as_bool())),
                        }
                    }
                }
            }
            Expr::Binary { op, left, right } => {
                // `Single` в `&` — печатаме с 7 значещи цифри, както Excel.
                //
                // `eval_binop` е чиста функция без достъп до `var_types`,
                // затова конверсията е тук, където `self` е налично.
                // Засяга САМО `&`: аритметиката трябва да работи с числата.
                //
                //   Dim s As Single : s = 0.1
                //   "a=" & s   →  "a=0.1"       (преди: "a=0.10000000149011612")
                let lv = self.eval(left)?;
                let rv = self.eval(right)?;
                if *op == BinOp::Concat {
                    let lv = self.concat_operand(left, lv);
                    let rv = self.concat_operand(right, rv);
                    return eval_binop(*op, lv, rv);
                }
                eval_binop(*op, lv, rv)
            }
        }
    }

    /// Четене на свойство от Excel обект (`.Value`, `.Text`, `.Formula`, `.Count`, `.Rows`).
    fn excel_member_get(&mut self, id: usize, member: &str) -> VbaResult<VbaValue> {
        use crate::excel::glue;
        let xref = self.objects[id]
            .excel
            .clone()
            .ok_or_else(|| VbaError::runtime("not an Excel object"))?;
        match member.to_lowercase().as_str() {
            "value" | "value2" => glue::read_range_value(&self.excel, &xref),
            "text" => glue::read_range_text(&self.excel, &xref, false),
            "formula" => glue::read_range_text(&self.excel, &xref, true),
            "name" => Ok(VbaValue::Str(match &xref {
                crate::objects::ExcelRef::Worksheet { sheet, .. } => sheet.clone(),
                crate::objects::ExcelRef::Range { address, .. } => address.clone(),
            })),
            "address" => Ok(VbaValue::Str(match &xref {
                crate::objects::ExcelRef::Range { address, .. } => address.clone(),
                crate::objects::ExcelRef::Worksheet { sheet, .. } => sheet.clone(),
            })),
            "usedrange" => {
                let o = glue::used_range(&self.excel, &xref)?;
                let oid = self.objects.len();
                self.objects.push(o);
                Ok(VbaValue::Object(oid))
            }
            // `.Rows` / `.Columns` → псевдо-обект с `.Count`
            // `ws.Calculate` (без скоби) — маркира всички формули като стари.
            "calculate" | "calculatefull" => {
                let (book, sheet) = match &xref {
                    crate::objects::ExcelRef::Worksheet { book, sheet } => (*book, sheet.clone()),
                    crate::objects::ExcelRef::Range { book, sheet, .. } => (*book, sheet.clone()),
                };
                if let Some(wb) = self.excel.workbooks.get_mut(book) {
                    if let Some(ws) = wb.sheet_mut(&sheet) {
                        ws.invalidate_all_formulas();
                    }
                }
                Ok(VbaValue::Empty)
            }
            "rows" | "columns" => {
                let key = member.to_lowercase();
                let (rows, cols) = glue::range_size(&self.excel, &xref)?;
                let mut o = VbaObject::new(if key == "rows" {
                    "RangeRows"
                } else {
                    "RangeColumns"
                });
                o.set(
                    "count",
                    VbaValue::Int(if key == "rows" { rows } else { cols }),
                );
                let oid = self.objects.len();
                self.objects.push(o);
                Ok(VbaValue::Object(oid))
            }
            "count" => {
                // `.UsedRange.Rows.Count` стига тук през Rows обект;
                // за Range/Worksheet връщаме брой клетки.
                let (rows, cols) = glue::range_size(&self.excel, &xref)?;
                Ok(VbaValue::Int(rows * cols))
            }
            other => Err(VbaError::runtime(format!(
                "Excel: unsupported property '{}'",
                other
            ))),
        }
    }

    /// Извикване на метод/свойство с аргументи върху Excel обект
    /// (`ws.Range("A1")`, `r.Cells(1,1)`).
    fn excel_member_call(
        &mut self,
        id: usize,
        member: &str,
        args: &[VbaValue],
    ) -> VbaResult<VbaValue> {
        use crate::excel::glue;
        use crate::objects::{ExcelRef, VbaObject};
        let xref = self.objects[id]
            .excel
            .clone()
            .ok_or_else(|| VbaError::runtime("not an Excel object"))?;
        let m = member.to_lowercase();
        let obj = match m.as_str() {
            // `ws.Calculate` / `r.Calculate` — емулаторът НЕ може да смята
            // формули, затова маркира всички като остарели (видимо), вместо
            // да остави старото кеширано число (тиха грешка).
            "calculate" | "calculatefull" => {
                let (book, sheet) = match &xref {
                    ExcelRef::Worksheet { book, sheet } => (*book, sheet.clone()),
                    ExcelRef::Range { book, sheet, .. } => (*book, sheet.clone()),
                };
                if let Some(wb) = self.excel.workbooks.get_mut(book) {
                    if let Some(ws) = wb.sheet_mut(&sheet) {
                        ws.invalidate_all_formulas();
                    }
                }
                return Ok(VbaValue::Empty);
            }
            "range" => {
                // `ws.Range("A1")` — същият лист.
                let (book, sheet) = match &xref {
                    ExcelRef::Worksheet { book, sheet } => (*book, sheet.clone()),
                    ExcelRef::Range { book, sheet, .. } => (*book, sheet.clone()),
                };
                let addr = args.first().map(|v| v.as_string()).unwrap_or_default();
                let addr = glue::range_bounds(&addr)
                    .map(|(r1, c1, r2, c2)| {
                        if r1 == r2 && c1 == c2 {
                            crate::excel::model::make_addr(r1, c1)
                        } else {
                            format!(
                                "{}:{}",
                                crate::excel::model::make_addr(r1, c1),
                                crate::excel::model::make_addr(r2, c2)
                            )
                        }
                    })
                    .unwrap_or(addr);
                VbaObject::new_excel(
                    "Range",
                    ExcelRef::Range {
                        book,
                        sheet,
                        address: addr,
                    },
                )
            }
            "cells" => {
                let (book, sheet) = match &xref {
                    ExcelRef::Worksheet { book, sheet } => (*book, sheet.clone()),
                    ExcelRef::Range { book, sheet, .. } => (*book, sheet.clone()),
                };
                let row = args.first().and_then(|v| v.as_int()).unwrap_or(0);
                let col = args.get(1).and_then(|v| v.as_int()).unwrap_or(0);
                VbaObject::new_excel(
                    "Range",
                    ExcelRef::Range {
                        book,
                        sheet,
                        address: crate::excel::model::make_addr(row.max(1), col.max(1)),
                    },
                )
            }
            // `.Rows.Count` / `.Columns.Count` — ползваме лек псевдо-обект.
            "rows" | "columns" => {
                let (rows, cols) = glue::range_size(&self.excel, &xref)?;
                let mut o = VbaObject::new(if m == "rows" {
                    "RangeRows"
                } else {
                    "RangeColumns"
                });
                o.set(
                    "count",
                    VbaValue::Int(if m == "rows" { rows } else { cols }),
                );
                o
            }
            other => {
                return Err(VbaError::runtime(format!(
                    "Excel: unsupported method '{}'",
                    other
                )))
            }
        };
        let oid = self.objects.len();
        self.objects.push(obj);
        Ok(VbaValue::Object(oid))
    }

    fn is_class_instance(&self, id: usize) -> bool {
        self.objects
            .get(id)
            .map(|o| o.class_name.is_some())
            .unwrap_or(false)
    }

    /// Ако класът има `Property Get <member>`, извиква го. Иначе `None`.
    fn try_property_get(&mut self, id: usize, member: &str) -> VbaResult<Option<VbaValue>> {
        let class_name = match self.objects.get(id).and_then(|o| o.class_name.clone()) {
            Some(c) => c,
            None => return Ok(None),
        };
        let qualified = format!("{}.{}::get", class_name, member);
        if self.procedures.contains(&qualified) {
            let obj_val = VbaValue::Object(id);
            return self.call_method_key(&obj_val, &qualified, &[]).map(Some);
        }
        Ok(None)
    }

    /// `obj.Method(args)` за потребителски клас: метод или `Property Get`.
    fn class_member_call(
        &mut self,
        id: usize,
        member: &str,
        args: &[VbaValue],
    ) -> VbaResult<VbaValue> {
        let class_name = self
            .objects
            .get(id)
            .and_then(|o| o.class_name.clone())
            .ok_or_else(|| VbaError::runtime("not a user-defined class"))?;
        // 1) обикновен метод
        let plain = format!("{}.{}", class_name, member);
        if self.procedures.contains(&plain) {
            let obj_val = VbaValue::Object(id);
            return self.call_method_key(&obj_val, &plain, args);
        }
        // 2) Property Get (може да приема аргументи, напр. `obj.Item(2)`)
        let getter = format!("{}.{}::get", class_name, member);
        if self.procedures.contains(&getter) {
            let obj_val = VbaValue::Object(id);
            return self.call_method_key(&obj_val, &getter, args);
        }
        Err(VbaError::runtime(format!(
            "class {} has no method/property '{}'",
            class_name, member
        )))
    }

    /// `obj.Prop = v` / `Set obj.Prop = v` за потребителски клас.
    fn set_property(
        &mut self,
        id: usize,
        member: &str,
        value: VbaValue,
        is_set: bool,
    ) -> VbaResult<()> {
        let class_name = self
            .objects
            .get(id)
            .and_then(|o| o.class_name.clone())
            .ok_or_else(|| VbaError::runtime("set_property: not a user-defined class"))?;
        let let_key = format!("{}.{}::let", class_name, member);
        let set_key = format!("{}.{}::set", class_name, member);

        // `Set obj.Prop = obj2` → PropertySet; `obj.Prop = 5` → PropertyLet.
        // Ако има само един от двата, ползваме него.
        let key = if is_set && self.procedures.contains(&set_key) {
            Some(set_key)
        } else if self.procedures.contains(&let_key) {
            Some(let_key)
        } else if self.procedures.contains(&set_key) {
            Some(set_key)
        } else {
            None
        };

        match key {
            Some(key) => {
                let obj_val = VbaValue::Object(id);
                self.call_method_key(&obj_val, &key, &[value])?;
                Ok(())
            }
            None => {
                // Няма Property Let/Set → директен запис в полето (VBA го прави
                // така за public fields).
                self.objects[id].set(member, value);
                Ok(())
            }
        }
    }

    /// Индексиране на произволна стойност: масив (1D/2D), Collection, Dictionary.
    /// Използва се от `Expr::Index` (`fnFoo()(1)`) и от `a(i)` когато `a` е
    /// израз, а не име.
    /// Запис по индекс/ключ: `d(k) = v` / `Set d(k) = obj`.
    ///
    /// Измерено в реален Excel (`ProbeDict.bas`):
    /// | Обект | `d(k) = v` |
    /// |---|---|
    /// | Dictionary, липсващ ключ | **добавя** (`Count` +1) |
    /// | Dictionary, съществуващ | презаписва |
    /// | Collection, съществуващ индекс | презаписва |
    /// | Collection, липсващ индекс | **Runtime error** |
    ///
    /// Затова Dictionary добавя, а Collection само презаписва.
    fn index_set(&mut self, id: usize, key: VbaValue, value: VbaValue) -> VbaResult<()> {
        let type_name = self.objects[id].type_name.to_lowercase();
        match type_name.as_str() {
            "dictionary" => {
                let entries = self.objects[id].dict_entries.as_mut().unwrap();
                match entries.iter_mut().find(|(k, _)| k == &key) {
                    Some((_, v)) => *v = value,
                    None => entries.push((key, value)),
                }
                Ok(())
            }
            "collection" => {
                let entries = self.objects[id].collection_entries.as_mut().unwrap();
                // 1-based индекс или ключ (низ).
                let by_key = entries
                    .iter()
                    .rposition(|e| e.key.as_deref() == Some(key.as_string().as_str()));
                let slot = match by_key {
                    Some(i) => Some(i),
                    None => {
                        let idx = key.as_int().unwrap_or(0);
                        if idx >= 1 && (idx as usize) <= entries.len() {
                            Some((idx - 1) as usize)
                        } else {
                            None
                        }
                    }
                };
                match slot {
                    Some(i) => {
                        entries[i].item = value;
                        Ok(())
                    }
                    None => Err(VbaError::runtime(format!(
                        "Collection.Item: no such element ({})",
                        key.as_string()
                    ))),
                }
            }
            other => Err(VbaError::runtime(format!(
                "'{}': does not support write by index",
                other
            ))),
        }
    }

    fn index_value(&mut self, obj: VbaValue, keys: &[VbaValue]) -> VbaResult<VbaValue> {
        match &obj {
            VbaValue::Array(arr) => {
                let data = arr.borrow();
                let as_i = |k: &VbaValue| k.as_int().unwrap_or(0);
                let got = if keys.len() == 1 {
                    data.get(as_i(&keys[0]))
                } else if keys.len() == 2 {
                    data.get2(as_i(&keys[0]), as_i(&keys[1]))
                } else {
                    None
                };
                match got {
                    Some(v) => Ok(v.clone()),
                    None => {
                        let dims: Vec<String> = (0..data.ndims as usize)
                            .map(|k| {
                                let (l, u) = data.dims[k];
                                format!("{}..{}", l, u)
                            })
                            .collect();
                        Err(VbaError::runtime(format!(
                            "index ({}): out of bounds ({})",
                            keys.iter()
                                .map(|i| i.as_string())
                                .collect::<Vec<_>>()
                                .join(", "),
                            dims.join(", ")
                        )))
                    }
                }
            }
            VbaValue::Object(_) => {
                // Ключът минава КАКЪТО Е: Dictionary ключът е `VbaValue`
                // (низ или число), Collection приема 1-based индекс или ключ.
                let key = if keys.len() == 1 {
                    keys[0].clone()
                } else {
                    VbaValue::Empty
                };
                self.member_call(&obj, "Item", &[key])
            }
            _ => Err(VbaError::runtime(
                "indexing a value that is not an array/object",
            )),
        }
    }

    fn member_get(&mut self, obj_val: &VbaValue, member: &str) -> VbaResult<VbaValue> {
        if let VbaValue::Object(id) = obj_val {
            // Excel обекти (Range / Worksheet): .Value, .Text, .Formula, ...
            if self.objects[*id].excel.is_some() {
                return self.excel_member_get(*id, member);
            }
            // Потребителски клас: Property Get → метод без аргументи → поле.
            if self.is_class_instance(*id) {
                if let Some(v) = self.try_property_get(*id, member)? {
                    return Ok(v);
                }
                // `Me.Greeting` / `obj.Foo` без скоби, когато `Foo` е Function/Sub.
                let class_name = self.objects[*id].class_name.clone().unwrap_or_default();
                let plain = format!("{}.{}", class_name, member);
                if self.procedures.contains(&plain) {
                    let obj_val = VbaValue::Object(*id);
                    return self.call_method_key(&obj_val, &plain, &[]);
                }
                let obj = &self.objects[*id];
                if let Some(v) = obj.get(member) {
                    return Ok(v.clone());
                }
                return Err(VbaError::runtime(format!(
                    "class {} has no property '{}'",
                    obj.type_name, member
                )));
            }
            let type_name = self
                .objects
                .get(*id)
                .map(|o| o.type_name.to_lowercase())
                .ok_or_else(|| VbaError::runtime("invalid object"))?;
            // Dictionary properties без скоби: `d.Count`, `d.Keys`, `d.Items`
            if type_name == "dictionary" {
                return self.dictionary_call(*id, &member.to_lowercase(), &[]);
            }
            // Collection properties без скоби: `c.Count`
            if type_name == "collection" {
                return self.collection_call(*id, &member.to_lowercase(), &[]);
            }
            // RegExp свойства без скоби: `re.Pattern`, `re.Global` (четат props).
            let obj = self
                .objects
                .get(*id)
                .ok_or_else(|| VbaError::runtime("invalid object"))?;
            if let Some(v) = obj.get(member) {
                return Ok(v.clone());
            }
            return Err(VbaError::runtime(format!(
                "object {} has no property '{}'",
                obj.type_name, member
            )));
        }
        Err(VbaError::runtime("member access on a non-object"))
    }

    fn member_call(
        &mut self,
        obj_val: &VbaValue,
        member: &str,
        args: &[VbaValue],
    ) -> VbaResult<VbaValue> {
        if let VbaValue::Object(id) = obj_val {
            // Excel обект: `ws.Range("A1")`, `r.Cells(1,1)`, `.Rows.Count`
            if self.objects[*id].excel.is_some() {
                return self.excel_member_call(*id, member, args);
            }
            // Потребителски клас: метод или Property Get с аргументи.
            if self.is_class_instance(*id) {
                return self.class_member_call(*id, member, args);
            }
            let obj = self
                .objects
                .get(*id)
                .ok_or_else(|| VbaError::runtime("invalid object"))?;
            let type_name = obj.type_name.to_lowercase();
            let member_lower = member.to_lowercase();

            // Специални обектни методи (мутиращи или зависещи от тип):
            if type_name == "dictionary" {
                return self.dictionary_call(*id, &member_lower, args);
            }
            if type_name == "collection" {
                return self.collection_call(*id, &member_lower, args);
            }
            // `VBScript.RegExp`: Test / Execute / Replace (+ props през .get)
            if type_name == "regexp" {
                if member_lower == "test" || member_lower == "execute" || member_lower == "replace"
                {
                    return self.regexp_call(*id, &member_lower, args);
                }
                if let Some(v) = obj.get(member) {
                    return Ok(v.clone());
                }
                return Err(VbaError::runtime(format!(
                    "RegExp has no member '{}'",
                    member
                )));
            }

            // ------------------------------------------------------------------
            // `Range.Address([RowAbsolute], [ColumnAbsolute])`
            //
            // Измерено в реален Excel (ProbeAddr.bas):
            //   Cells(1, 1).Address(True, False)  -> "$A$1"
            //   Cells(3, 2).Address(True, False)  -> "$B$3"
            //   Cells(28, 1).Address(True, False) -> "$AB$1"
            //
            // `True` = абсолютна (`$A$1`), `False` = относителна (`A1`).
            // По подразбиране и двете са `True` (както в VBA).
            //
            // Реален бъг: `fnColumnToLetter` в modFunctions.bas прави
            //   Split(Cells(1, n).Address(True, False), "$")(0)   ' очаква "A"
            // Без този метод `obj.get("address")` връщаше "A1" без
            // аргументите → Split("$") → ("A1",) → "A1" вместо "A".
            // ------------------------------------------------------------------
            if type_name == "range" && member_lower == "address" {
                let addr = obj
                    .get("address")
                    .map(|v| v.as_string())
                    .unwrap_or_default();
                let row_abs = args.first().map(|v| v.as_bool()).unwrap_or(true);
                let col_abs = args.get(1).map(|v| v.as_bool()).unwrap_or(true);
                return Ok(VbaValue::Str(apply_address_flags(&addr, row_abs, col_abs)));
            }

            let method_name = format!("{}.{}", type_name, member_lower);
            if let Some(f) = builtins::lookup(&method_name) {
                return f(args);
            }
            if let Some(v) = obj.get(member) {
                return Ok(v.clone());
            }
            return Err(VbaError::runtime(format!(
                "object {} has no method/property '{}'",
                obj.type_name, member
            )));
        }
        Err(VbaError::runtime("member_call on a non-object"))
    }

    /// Изчислява `.member` спрямо най-близкия `With` контекст
    /// (`Debug.Print .recordCount`). Връща `None`, когато няма `With` или
    /// членът не е достъпен.
    fn eval_with_member(&mut self, member: &str) -> Option<VbaValue> {
        let target = self.with_stack.last().cloned()?;
        let base = self.env.value(&target).unwrap_or(VbaValue::Empty);
        self.member_get(&base, member).ok()
    }

    /// Обхожда `With`-relative път от вида `a.b(...).c` върху target-а на
    /// най-близкия `With` и присвоява `value` на последния member.
    ///
    /// Работи „меко“: липсващите междинни членове стават `Empty` (обектният
    /// модел е плейсхолдър), а ако последният член е `Property Let/Set`,
    /// се вика той. Така `.font.Bold = True`, `.Value = 1`,
    /// `.Cells(1,1).Row = 5` не гърмят на реален VBA код.
    fn settle_with_path(
        &mut self,
        target_name: &str,
        path: &str,
        value: VbaValue,
    ) -> VbaResult<()> {
        let segs = split_member_path(path);
        let base = self.env.value(target_name).unwrap_or(VbaValue::Empty);
        let mut cur = base;
        for i in 0..segs.len() {
            let (name, args) = &segs[i];
            let is_last = i + 1 == segs.len();
            // 1) Последен член на потребителски клас → Property Let/Set.
            if is_last {
                if let VbaValue::Object(id) = cur {
                    if self.is_class_instance(id) {
                        self.set_property(id, name, value, false)?;
                        return Ok(());
                    }
                }
                // 2) Последен член върху обект, който пази props.
                if let VbaValue::Object(id) = cur {
                    self.objects[id].set(name, value);
                    return Ok(());
                }
            }
            // 3) Междинен член / метод: опитваме да го „изчислим“.
            cur = self.eval_member_path_step(cur, name, args);
        }
        Ok(())
    }

    /// Една стъпка от `With`-relative път: `name` (+ еventualni args) върху `cur`.
    /// Никога не връща грешка — при липса/несъвместимост връща `Empty`.
    fn eval_member_path_step(&mut self, cur: VbaValue, name: &str, args: &[String]) -> VbaValue {
        let args_vals: Vec<VbaValue> = args.iter().map(|a| parse_literal_token(a)).collect();
        match cur {
            VbaValue::Object(_) => {
                if args_vals.is_empty() {
                    self.member_get(&cur, name).unwrap_or(VbaValue::Empty)
                } else {
                    self.member_call(&cur, name, &args_vals)
                        .unwrap_or(VbaValue::Empty)
                }
            }
            // Не-обект (плейсхолдър от Excel/непознат тип) → по-нататък не се
            // знае нищо; връщаме Empty (следващите стъпки са no-op).
            _ => VbaValue::Empty,
        }
    }

    /// За `With`-relative израз-statement: струва ли си да опитваме?
    /// Истина само за изрази, които имат изчислими стъпки (обект/MSForms член).
    /// В момента „изчислими“ са Excel обектите; при липса на такъв
    /// statement-ът е no-op. (Избягва шум при `MSForms.ComboBox` и др.)
    fn is_op_path_relevant(&self, target_name: &str, _member: &str) -> bool {
        matches!(
            self.env.get(target_name).as_deref(),
            Some(VbaValue::Object(id)) if self.objects.get(*id).map(|o| o.excel.is_some()).unwrap_or(false)
        )
    }

    /// `Scripting.Dictionary` методи.
    fn dictionary_call(
        &mut self,
        id: usize,
        member: &str,
        args: &[VbaValue],
    ) -> VbaResult<VbaValue> {
        match member {
            "add" => {
                if args.len() < 2 {
                    return Err(VbaError::runtime("Dictionary.Add(key, item)"));
                }
                let key = args[0].clone();
                let val = args[1].clone();
                let entries = self.objects[id].dict_entries.as_ref().unwrap();
                if entries.iter().any(|(k, _)| k == &key) {
                    // Excel: Err 457 "This key is already associated with an
                    // element of this collection". Преди беше голо съобщение
                    // без номер, значи `On Error Resume Next` + `Err.Number`
                    // не можеше да го различи. Виж `_FIXED.md`, бъг 61.
                    return Err(VbaError::runtime(
                        "Err#457|VBAProject|This key is already associated \
                         with an element of this collection",
                    ));
                }
                self.objects[id]
                    .dict_entries
                    .as_mut()
                    .unwrap()
                    .push((key, val));
                Ok(VbaValue::Empty)
            }
            "exists" => {
                let key = args.first().cloned().unwrap_or(VbaValue::Empty);
                let entries = self.objects[id].dict_entries.as_ref().unwrap();
                let found = entries.iter().any(|(k, _)| k == &key);
                Ok(VbaValue::Bool(found))
            }
            "count" => {
                let n = self.objects[id].dict_entries.as_ref().unwrap().len();
                Ok(VbaValue::Int(n as i64))
            }
            "item" => {
                let key = args.first().cloned().unwrap_or(VbaValue::Empty);
                let entries = self.objects[id].dict_entries.as_ref().unwrap();
                match entries.iter().find(|(k, _)| k == &key) {
                    Some((_, v)) => Ok(v.clone()),
                    None => Ok(VbaValue::Empty),
                }
            }
            "remove" => {
                let key = args.first().cloned().unwrap_or(VbaValue::Empty);
                let entries = self.objects[id].dict_entries.as_mut().unwrap();
                let before = entries.len();
                entries.retain(|(k, _)| k != &key);
                if entries.len() == before {
                    return Err(VbaError::runtime("Dictionary.Remove: key not found"));
                }
                Ok(VbaValue::Empty)
            }
            "removeall" => {
                self.objects[id].dict_entries.as_mut().unwrap().clear();
                Ok(VbaValue::Empty)
            }
            "keys" => {
                let entries = self.objects[id].dict_entries.as_ref().unwrap();
                let keys: Vec<VbaValue> = entries.iter().map(|(k, _)| k.clone()).collect();
                Ok(VbaValue::Array(Rc::new(RefCell::new(
                    crate::value::VbaArrayData::with_lb(0, keys),
                ))))
            }
            "items" => {
                let entries = self.objects[id].dict_entries.as_ref().unwrap();
                let items: Vec<VbaValue> = entries.iter().map(|(_, v)| v.clone()).collect();
                Ok(VbaValue::Array(Rc::new(RefCell::new(
                    crate::value::VbaArrayData::with_lb(0, items),
                ))))
            }
            other => Err(VbaError::runtime(format!(
                "Dictionary: unsupported method '{}'",
                other
            ))),
        }
    }

    /// `VBA.Collection` методи.
    ///
    /// Забележка: `.Item` е **1-based** (за разлика от масивите, които са 0-based
    /// по подразбиране). Може да приема и индекс (1..Count), и низов ключ.
    fn collection_call(
        &mut self,
        id: usize,
        member: &str,
        args: &[VbaValue],
    ) -> VbaResult<VbaValue> {
        use crate::objects::CollectionEntry;

        match member {
            "add" => {
                // .Add item [, key] [, before] [, after]
                if args.is_empty() {
                    return Err(VbaError::runtime("Collection.Add(item [, key])"));
                }
                let item = args[0].clone();
                let key = args.get(1).map(|v| v.as_string()).filter(|s| !s.is_empty());
                // before / after — приемаме само като индекс; ако са подадени,
                // вмъкваме преди/след съответната позиция (1-based).
                let entries_opt = self.objects[id].collection_entries.as_ref().unwrap();
                if let Some(k) = &key {
                    if entries_opt
                        .iter()
                        .any(|e| e.key.as_deref() == Some(k.as_str()))
                    {
                        return Err(VbaError::runtime(format!(
                            "Collection.Add: key '{}' already exists",
                            k
                        )));
                    }
                }
                let entry = CollectionEntry {
                    item,
                    key: key.clone(),
                };
                let entries = self.objects[id].collection_entries.as_mut().unwrap();
                // before
                if let Some(b) = args.get(2) {
                    let idx = b.as_int().unwrap_or(0);
                    if idx >= 1 && (idx as usize) <= entries.len() {
                        entries.insert((idx - 1) as usize, entry);
                        return Ok(VbaValue::Empty);
                    }
                }
                // after
                if let Some(a) = args.get(3) {
                    let idx = a.as_int().unwrap_or(0);
                    if idx >= 0 && (idx as usize) <= entries.len() {
                        entries.insert(idx as usize, entry);
                        return Ok(VbaValue::Empty);
                    }
                }
                entries.push(entry);
                Ok(VbaValue::Empty)
            }
            "count" => {
                let n = self.objects[id].collection_entries.as_ref().unwrap().len();
                Ok(VbaValue::Int(n as i64))
            }
            "item" => {
                if args.is_empty() {
                    return Err(VbaError::runtime("Collection.Item(index_or_key)"));
                }
                let entries = self.objects[id].collection_entries.as_ref().unwrap();
                let key = args[0].clone();
                // низов ключ
                let found = entries
                    .iter()
                    .find(|e| e.key.as_deref() == Some(key.as_string().as_str()))
                    .or_else(|| {
                        // 1-based индекс
                        let idx = key.as_int().unwrap_or(0);
                        if idx >= 1 {
                            entries.get((idx - 1) as usize)
                        } else {
                            None
                        }
                    });
                match found {
                    Some(e) => Ok(e.item.clone()),
                    None => Err(VbaError::runtime(format!(
                        "Collection.Item: no such element ({})",
                        key.as_string()
                    ))),
                }
            }
            "remove" => {
                if args.is_empty() {
                    return Err(VbaError::runtime("Collection.Remove(index_or_key)"));
                }
                let entries = self.objects[id].collection_entries.as_mut().unwrap();
                let key = args[0].clone();
                let pos = entries
                    .iter()
                    .position(|e| e.key.as_deref() == Some(key.as_string().as_str()))
                    .or_else(|| {
                        let idx = key.as_int().unwrap_or(0);
                        if idx >= 1 && (idx as usize) <= entries.len() {
                            Some((idx - 1) as usize)
                        } else {
                            None
                        }
                    });
                match pos {
                    Some(i) => {
                        entries.remove(i);
                        Ok(VbaValue::Empty)
                    }
                    None => Err(VbaError::runtime(format!(
                        "Collection.Remove: no such element ({})",
                        key.as_string()
                    ))),
                }
            }
            other => Err(VbaError::runtime(format!(
                "Collection: unsupported method '{}'",
                other
            ))),
        }
    }

    /// `VBScript.RegExp` методи: `Test`, `Execute`, `Replace`.
    ///
    /// Метод се **не различава** от Property — `re.Test(s)` е member call, а
    /// `re.Pattern` е member get. Затова `regexp_call` се вика само за трите
    /// метода; свойствата отиват през нормалния `.get()`.
    fn regexp_call(&mut self, id: usize, member: &str, args: &[VbaValue]) -> VbaResult<VbaValue> {
        let (pattern, global, ignorecase) = {
            let o = &self.objects[id];
            (
                o.get("pattern").map(|v| v.as_string()).unwrap_or_default(),
                o.get("global").map(|v| v.as_bool()).unwrap_or(false),
                o.get("ignorecase").map(|v| v.as_bool()).unwrap_or(false),
            )
        };
        let re = MiniRegex::new(&pattern, ignorecase).map_err(VbaError::runtime)?;
        match member {
            "test" => {
                let s = args.first().map(|v| v.as_string()).unwrap_or_default();
                Ok(VbaValue::Bool(re.is_match(&s)))
            }
            "execute" => {
                let s = args.first().map(|v| v.as_string()).unwrap_or_default();
                // `Execute` връща `MatchCollection` в реален VBA. Без пълен COM
                // модел връщаме **масив от съвпадналите низове** (0-based), за
                // да работи `For Each m In .Execute(s)` / `(0)(i)`.
                let chars: Vec<char> = s.chars().collect();
                let spans = re.find_all(&s, global);
                let vals: Vec<VbaValue> = spans
                    .into_iter()
                    .map(|(a, b)| VbaValue::Str(chars[a..b].iter().collect()))
                    .collect();
                Ok(VbaValue::Array(Rc::new(RefCell::new(
                    crate::value::VbaArrayData::with_lb(0, vals),
                ))))
            }
            "replace" => {
                let s = args.first().map(|v| v.as_string()).unwrap_or_default();
                let rep = args.get(1).map(|v| v.as_string()).unwrap_or_default();
                Ok(VbaValue::Str(re.replace(&s, &rep, global)))
            }
            other => Err(VbaError::runtime(format!(
                "RegExp: unsupported method '{}'",
                other
            ))),
        }
    }

    fn match_case(&mut self, subject: &VbaValue, clause: &CaseClause) -> VbaResult<bool> {
        match clause {
            CaseClause::Else => Ok(true),
            // `Case 1, 3 To 5, Is > 10` — съвпада, ако ЛОЙ от вътрешните.
            CaseClause::AnyOf(items) => {
                for item in items {
                    if self.match_case(subject, item)? {
                        return Ok(true);
                    }
                }
                Ok(false)
            }
            CaseClause::Values(vals) => {
                for v in vals {
                    let target = self.eval(v)?;
                    if values_equal(subject, &target) {
                        return Ok(true);
                    }
                }
                Ok(false)
            }
            CaseClause::Range(from_expr, to_expr) => {
                let from = self.eval(from_expr)?;
                let to = self.eval(to_expr)?;
                if let (Some(s), Some(f), Some(t)) =
                    (subject.as_number(), from.as_number(), to.as_number())
                {
                    Ok(s >= f && s <= t)
                } else {
                    let s = subject.as_string();
                    Ok(s >= from.as_string() && s <= to.as_string())
                }
            }
            CaseClause::Is(op, rhs_expr) => {
                let rhs = self.eval(rhs_expr)?;
                let cmp = cmp_values(subject, &rhs);
                Ok(match op {
                    BinOp::Eq => cmp == std::cmp::Ordering::Equal,
                    BinOp::Ne => cmp != std::cmp::Ordering::Equal,
                    BinOp::Lt => cmp == std::cmp::Ordering::Less,
                    BinOp::Le => cmp != std::cmp::Ordering::Greater,
                    BinOp::Gt => cmp == std::cmp::Ordering::Greater,
                    BinOp::Ge => cmp != std::cmp::Ordering::Less,
                    _ => false,
                })
            }
        }
    }
}

/// `str Like pattern` — VBA wildcard сравнение (Option Compare Binary).
///
/// Правила (VB6/VBA `Like`):
/// | Шаблон | Значение |
/// |---|---|
/// | `*` | нула или повече знака |
/// | `?` | точно един знак |
/// | `#` | точно една цифра `0..9` |
/// | `[abc]` | един от изброените знаци |
/// | `[a-z]` | един от диапазона (вкл. границите) |
/// | `[!abc]` | нито един от изброените |
///
/// Измерено срещу реален Excel (`ProbeLike.bas`):
/// `"hello" Like "he*"` → `True`, `"hello" Like "h?llo"` → `True`,
/// `"abc123" Like "???###"` → `True`, `"Hello" Like "h*"` → **`False`**
/// (Binary сравнение е case-sensitive).
///
/// Изпълнението е класически backtracking: `*` запомня позиция за връщане,
/// затова е линейно по дължина (върви по `s` и при неуспех разширява `*`).
fn like_match(s: &str, pat: &str) -> bool {
    let s: Vec<char> = s.chars().collect();
    let p: Vec<char> = pat.chars().collect();
    let (mut si, mut pi) = (0usize, 0usize);
    // Последна позиция на `*` (в шаблона) и колко знака е погълнала.
    let mut star_p: Option<usize> = None;
    let mut star_s = 0usize;

    while si < s.len() {
        if pi < p.len() {
            match p[pi] {
                '*' => {
                    star_p = Some(pi);
                    star_s = si;
                    pi += 1;
                    continue;
                }
                '?' => {
                    si += 1;
                    pi += 1;
                    continue;
                }
                '#' => {
                    if s[si].is_ascii_digit() {
                        si += 1;
                        pi += 1;
                        continue;
                    }
                }
                '[' => {
                    if let Some((end, ok)) = match_class(&p, pi, s[si]) {
                        if ok {
                            si += 1;
                            pi = end;
                            continue;
                        }
                        // Не съвпада → падаме в backtrack по-долу.
                    } else {
                        // Липсва `]` — третираме `[` буквално.
                        if s[si] == '[' {
                            si += 1;
                            pi += 1;
                            continue;
                        }
                    }
                }
                c => {
                    if c == s[si] {
                        si += 1;
                        pi += 1;
                        continue;
                    }
                }
            }
        }
        // Не съвпада: ако има `*`, поглъщаме още един знак и опитваме пак.
        match star_p {
            Some(sp) => {
                star_s += 1;
                si = star_s;
                pi = sp + 1;
            }
            None => return false,
        }
    }
    // Останалите `*` в шаблона съвпадат с празен низ.
    while pi < p.len() && p[pi] == '*' {
        pi += 1;
    }
    pi == p.len()
}

/// Разпознава `[...]` в шаблона на `Like`, започващ на `p[start] == '['`.
/// Връща `Some((индекс след ']', съвпада ли c))`; `None` при липсващ `]`.
fn match_class(p: &[char], start: usize, c: char) -> Option<(usize, bool)> {
    let mut i = start + 1;
    // `[!...]` (или `[^...]` — VBA приема само `!`, но `^` не вреди)
    let mut negate = false;
    if i < p.len() && (p[i] == '!' || p[i] == '^') {
        negate = true;
        i += 1;
    }
    let mut matched = false;
    let mut first = true;
    while i < p.len() {
        if p[i] == ']' && !first {
            return Some((i + 1, matched != negate));
        }
        first = false;
        // `[]` в началото е литерален `]`.
        let lo = p[i];
        if i + 2 < p.len() && p[i + 1] == '-' && p[i + 2] != ']' {
            let hi = p[i + 2];
            if lo <= c && c <= hi {
                matched = true;
            }
            i += 3;
        } else {
            if lo == c {
                matched = true;
            }
            i += 1;
        }
    }
    None
}

/// Разгъва `Index`-верига до `(родителски израз, последен ключ)`.
///
/// `d(k1)(k2)(k3)` → `Index{ Index{ Index{Var(d),[k1]}, [k2] }, [k3]}`
/// Използва се от `IndexTargetAssign`, за да намери КЪДЕ да запише.
///
/// Връща `None`, ако `e` не е `Index` с точно един индекс (2D индекс не се
/// поддържа тук — той минава през `IndexAssign`/`SetIndexAssign`).
fn split_last_index(e: &Expr) -> Option<(Expr, Expr)> {
    match e {
        Expr::Index { target, index } if index.len() == 1 => {
            Some((target.as_ref().clone(), index[0].clone()))
        }
        _ => None,
    }
}

/// Сравнява две VBA стойности за `Select Case` equality.
fn values_equal(a: &VbaValue, b: &VbaValue) -> bool {
    match (a, b) {
        (VbaValue::Int(x), VbaValue::Int(y)) => x == y,
        (VbaValue::Str(x), VbaValue::Str(y)) => x == y,
        (VbaValue::Bool(x), VbaValue::Bool(y)) => x == y,
        (VbaValue::Empty, VbaValue::Empty) => true,
        _ => match (a.as_number(), b.as_number()) {
            (Some(x), Some(y)) => (x - y).abs() < f64::EPSILON,
            _ => a.as_string() == b.as_string(),
        },
    }
}

/// Прилага `Address(RowAbsolute, ColumnAbsolute)` върху A1 адрес.
///
/// `"A1", true, false`  → `"$A1"`
/// `"A1", true, true`   → `"$A$1"` (по подразбиране в VBA)
/// `"A1", false, false` → `"A1"`
/// `"B3", true, false`  → `"$B3"`
///
/// Не пипа диапазони (`"A1:B5"`) — MVP.
fn apply_address_flags(addr: &str, row_abs: bool, col_abs: bool) -> String {
    // Диапазон — връщаме както е (не сме измервали как се държи).
    if addr.contains(':') {
        return addr.to_string();
    }
    // Разделяме буквената част (колона) от цифрите (ред).
    let bytes = addr.as_bytes();
    let mut split = 0;
    while split < bytes.len() && bytes[split].is_ascii_alphabetic() {
        split += 1;
    }
    let (letters, digits) = addr.split_at(split);
    let col_part = if col_abs {
        format!("${}", letters)
    } else {
        letters.to_string()
    };
    let row_part = if row_abs {
        format!("${}", digits)
    } else {
        digits.to_string()
    };
    format!("{}{}", col_part, row_part)
}

/// `TypeName(s)` / `VarType(s)` за променлива, декларирана `As Single`.
///
/// Връща `Some(стойност)` когато отговорът трябва да дойде от
/// **декларирания тип**, а не от представянето на стойността; `None`
/// иначе (тогава се ползва обикновеният builtin).
///
/// ## Защо е нужно
///
/// Емулаторът има един дробен тип (`Float(f64)`), а Excel отговаря по
/// декларирания тип:
///
/// | Код | Excel | Емулатор без тази функция |
/// |---|---|---|
/// | `Dim s As Single : TypeName(s)` | `"Single"` | `"Double"` ❌ |
/// | `Dim s As Single : VarType(s)` | `4` (`vbSingle`) | `5` ❌ |
/// | `TypeName(CSng(1.5))` | `"Double"`* | `"Double"` ✅ |
///
/// \* `CSng` връща Single, но `TypeName` на **израз** дава `"Double"` в
/// нашия емулатор — документирано ограничение (`builtins/math/csng.md`).
///
/// Затова проверката е тук, в `Expr::Call`: само там AST-ът още пази
/// **името** на аргумента. `invoke` вижда само стойността.
///
/// **Важи само за числови стойности** — `Str`/`Empty`/`Null` си остават
/// каквито са (в `Dim s As Single : s = "abc"` Excel би дал Err 13, но
/// ние не проверяваме типове на присвояване).
fn single_type_query(
    name: &str,
    args: &[Expr],
    var_types: &std::collections::HashMap<String, String>,
) -> Option<VbaValue> {
    let is_typename = name.eq_ignore_ascii_case("TypeName");
    let is_vartype = name.eq_ignore_ascii_case("VarType");
    if !is_typename && !is_vartype {
        return None;
    }
    let Expr::Var(var_name) = args.first()? else {
        return None; // `TypeName(CSng(x))` — не е име, оставяме builtin-а
    };
    let declared = var_types.get(&var_name.to_lowercase())?;
    if !declared.eq_ignore_ascii_case("single") {
        return None;
    }
    Some(if is_typename {
        VbaValue::Str("Single".to_string())
    } else {
        VbaValue::Int(4) // vbSingle
    })
}

/// Default стойност по тип (за `Dim x As Long` → 0).
fn default_value(type_name: Option<&str>) -> VbaValue {
    match type_name.map(|s| s.to_lowercase()).as_deref() {
        Some("long") | Some("integer") | Some("byte") => VbaValue::Int(0),
        Some("double") | Some("single") | Some("currency") => VbaValue::Float(0.0),
        Some("date") => VbaValue::Date(0.0),
        Some("string") => VbaValue::Str(String::new()),
        Some("boolean") => VbaValue::Bool(false),
        Some("object") => VbaValue::Nothing,
        _ => VbaValue::Empty,
    }
}

/// Аритметика/сравнения по VBA правила.
fn eval_binop(op: BinOp, l: VbaValue, r: VbaValue) -> VbaResult<VbaValue> {
    // VBA `&` е ИЗКЛЮЧЕНИЕ от null-propagation: Null се третира като "".
    // `"a" & Null` е `"a"`, не `Null` и не `"aNull"`.
    // Затова `&` се обработва ПРЕДИ общата проверка по-долу.
    // Виж `docs/ai/_FIXED.md`.
    if op == BinOp::Concat {
        let ls = match &l {
            VbaValue::Null => String::new(),
            other => other.as_string(),
        };
        let rs = match &r {
            VbaValue::Null => String::new(),
            other => other.as_string(),
        };
        return Ok(VbaValue::Str(format!("{}{}", ls, rs)));
    }
    if matches!(l, VbaValue::Null) || matches!(r, VbaValue::Null) {
        return Ok(VbaValue::Null);
    }
    match op {
        // недостижимо (обработено горе), но компилаторът иска клон
        BinOp::Concat => unreachable!(),
        BinOp::Add
        | BinOp::Sub
        | BinOp::Mul
        | BinOp::Div
        | BinOp::IntDiv
        | BinOp::Mod
        | BinOp::Pow => {
            let a = l.as_number().ok_or_else(|| {
                VbaError::runtime(format!(
                    "{:?}: left operand is not a number ({})",
                    op,
                    l.type_name()
                ))
            })?;
            let b = r.as_number().ok_or_else(|| {
                VbaError::runtime(format!(
                    "{:?}: right operand is not a number ({})",
                    op,
                    r.type_name()
                ))
            })?;
            let res = match op {
                BinOp::Add => a + b,
                BinOp::Sub => a - b,
                BinOp::Mul => a * b,
                BinOp::Div => {
                    if b == 0.0 {
                        return Err(VbaError::runtime("division by zero"));
                    }
                    a / b
                }
                BinOp::IntDiv => {
                    if b == 0.0 {
                        return Err(VbaError::runtime("division by zero"));
                    }
                    // VBA `\` е ЦЕЛОЧИСЛЕНО деление с ОТСЯВАНЕ към нула
                    // (truncate), НЕ floor. Проверено срещу реален Excel:
                    //   -7 \ 2 = -3   (floor би дало -4)
                    //    7 \ -2 = -3  (floor би дало -4)
                    return Ok(VbaValue::Int((a / b).trunc() as i64));
                }
                BinOp::Mod => {
                    if b == 0.0 {
                        return Err(VbaError::runtime("Mod: division by zero"));
                    }
                    // VBA `Mod` запазва знака на ДЕЛИМОТО (както C `%`), не
                    // математическия модул. Проверено срещу реален Excel:
                    //   -7 Mod 3 = -1   (rem_euclid би дало 2)
                    //    7 Mod -3 =  1
                    return Ok(VbaValue::Int((a % b) as i64));
                }
                BinOp::Pow => a.powf(b),
                _ => unreachable!(),
            };
            // VBA: `Date + число` / `Date - число` остава `Date` (важно за
            // `DateSerial(...) + TimeSerial(...)`). `Date + Date` също е Date.
            // Но `Date - Date` е ЧИСЛО (дни).
            let l_date = matches!(l, VbaValue::Date(_));
            let r_date = matches!(r, VbaValue::Date(_));
            let date_result = match op {
                BinOp::Add => l_date || r_date,
                BinOp::Sub => l_date != r_date,
                _ => false,
            };
            if date_result {
                return Ok(VbaValue::Date(res));
            }
            Ok(VbaValue::Float(res))
        }
        // `str Like pattern` — wildcard сравнение.
        //
        // VBA (Option Compare Binary, което е и нашето по подразбиране):
        //   `*`  → нула или повече знака
        //   `?`  → точно един знак
        //   `#`  → точно една ЦИФРА (0-9)
        //   `[abc]` / `[a-z]` → един от знаците / диапазон
        //   `[!abc]` → нито един от знаците
        //
        // Точките на сравнение: в `Like` `[a-z]` е диапазон, а `]` и `[` се
        // escape-ват с `[]` / `[[]`.
        BinOp::Like => Ok(VbaValue::Bool(like_match(&l.as_string(), &r.as_string()))),
        // `x Is Nothing` / `x Is y` — референтно сравнение.
        // VBA: двата обекта са "едно и също" само ако са един и същ обект
        // (или и двата Nothing). За нас: `Nothing` е `Empty`, обектите са
        // `Object(id)`; сравняваме по идентичност (id).
        BinOp::Is => {
            let same = match (&l, &r) {
                (VbaValue::Object(a), VbaValue::Object(b)) => a == b,
                (VbaValue::Nothing, VbaValue::Nothing) => true,
                (VbaValue::Empty, VbaValue::Empty) => true,
                (VbaValue::Nothing, VbaValue::Empty) | (VbaValue::Empty, VbaValue::Nothing) => true,
                _ => false,
            };
            Ok(VbaValue::Bool(same))
        }
        BinOp::Eq | BinOp::Ne | BinOp::Lt | BinOp::Le | BinOp::Gt | BinOp::Ge => {
            let cmp = cmp_values(&l, &r);
            let res = match op {
                BinOp::Eq => cmp == std::cmp::Ordering::Equal,
                BinOp::Ne => cmp != std::cmp::Ordering::Equal,
                BinOp::Lt => cmp == std::cmp::Ordering::Less,
                BinOp::Le => cmp != std::cmp::Ordering::Greater,
                BinOp::Gt => cmp == std::cmp::Ordering::Greater,
                BinOp::Ge => cmp != std::cmp::Ordering::Less,
                _ => unreachable!(),
            };
            Ok(VbaValue::Bool(res))
        }
        BinOp::And | BinOp::Or | BinOp::Xor => {
            // VBA: `And`/`Or`/`Xor` са BITWISE върху цели числа.
            // `True And 15` = -1 And 15 = 15 (НЕ True!), `12 Xor 10` = 6.
            // Резултатът е Bool САМО когато и двата операнда са Bool.
            // Проверено срещу реален Excel (tests/excel_live).
            let l_is_bool = matches!(l, VbaValue::Bool(_));
            let r_is_bool = matches!(r, VbaValue::Bool(_));
            if l_is_bool && r_is_bool {
                let a = l.as_bool();
                let b = r.as_bool();
                return Ok(VbaValue::Bool(match op {
                    BinOp::And => a && b,
                    BinOp::Or => a || b,
                    BinOp::Xor => a ^ b,
                    _ => unreachable!(),
                }));
            }
            // Поне един е число → bitwise върху i64 (`Int` и `Float` и `Bool`
            // се свеждат до цяло; `as_int` вече дава -1 за True).
            if let (Some(a), Some(b)) = (l.as_int(), r.as_int()) {
                return Ok(VbaValue::Int(match op {
                    BinOp::And => a & b,
                    BinOp::Or => a | b,
                    BinOp::Xor => a ^ b,
                    _ => unreachable!(),
                }));
            }
            // Нечислови (Empty/Nothing) → логическа семантика като fallback.
            let a = l.as_bool();
            let b = r.as_bool();
            Ok(VbaValue::Bool(match op {
                BinOp::And => a && b,
                BinOp::Or => a || b,
                BinOp::Xor => a ^ b,
                _ => unreachable!(),
            }))
        }
    }
}

fn cmp_values(l: &VbaValue, r: &VbaValue) -> std::cmp::Ordering {
    if !matches!(l, VbaValue::Str(_)) && !matches!(r, VbaValue::Str(_)) {
        if let (Some(a), Some(b)) = (l.as_number(), r.as_number()) {
            return a.partial_cmp(&b).unwrap_or(std::cmp::Ordering::Equal);
        }
    }
    l.as_string().cmp(&r.as_string())
}

/// Дали `name` е `Err.<Member>` (вградено, не член на обект).
fn is_err_member(name: &str) -> bool {
    match name.split_once('.') {
        Some((head, _)) => head.eq_ignore_ascii_case("Err"),
        None => false,
    }
}

/// `ReDim Preserve`: оразмерява отново, запазвайки съществуващите елементи.
///
/// - 1D: просто `resize`.
/// - 2D: може да се променя само последната размерност (проверява се от викащия);
///   тук копираме ред по ред в новата (евентуално по-широка) матрица.
fn resize_preserve(
    old_dims: [(i64, i64); 2],
    old_ndims: u8,
    items: &[VbaValue],
    new_bounds: &[(i64, i64)],
) -> crate::value::VbaArrayData {
    let (l1, u1) = new_bounds[0];
    if new_bounds.len() == 1 || old_ndims == 1 {
        let total = (u1 - l1 + 1).max(0) as usize;
        let mut v = items.to_vec();
        v.resize(total, VbaValue::Empty);
        return crate::value::VbaArrayData::with_lb(l1, v);
    }
    let (l2, u2) = new_bounds[1];
    let rows = (u1 - l1 + 1).max(0) as usize;
    let cols = (u2 - l2 + 1).max(0) as usize;
    let old_cols = (old_dims[1].1 - old_dims[1].0 + 1).max(0) as usize;
    let old_rows = (old_dims[0].1 - old_dims[0].0 + 1).max(0) as usize;
    let mut out = vec![VbaValue::Empty; rows * cols];
    for r in 0..old_rows.min(rows) {
        for c in 0..old_cols.min(cols) {
            if let Some(v) = items.get(r * old_cols + c) {
                out[r * cols + c] = v.clone();
            }
        }
    }
    crate::value::VbaArrayData {
        dims: [(l1, u1), (l2, u2)],
        ndims: 2,
        items: out,
    }
}

/// Разделя `Err#<номер>|<source>|<описание>` на трите части.
///
/// Вътрешно пазим цялата информация в съобщението на `VbaError`, за да
/// оцелее през `?`-веригата. Форматът е фиксиран, защото идва само от
/// `Err.Raise` (вж. `invoke`).
fn split_err_msg(msg: &str) -> Option<(String, String, String)> {
    let rest = msg.strip_prefix("Err#")?;
    let mut parts = rest.splitn(3, '|');
    let num = parts.next()?.trim().to_string();
    let src = parts.next().unwrap_or("").to_string();
    let desc = parts.next().unwrap_or("").to_string();
    Some((num, src, desc))
}

/// `Err.Description` → само текстът на грешката.
fn err_description(msg: &str) -> String {
    if let Some((_, _, desc)) = split_err_msg(msg) {
        return desc;
    }
    // Стар формат `Err#N: text` (ако някъде е останал) — махаме префикса.
    if let Some(rest) = msg.strip_prefix("Err#") {
        if let Some(colon) = rest.find(':') {
            return rest[colon + 1..].trim_start().to_string();
        }
    }
    msg.to_string()
}

/// `Err.Source` → името на източника (`VBAProject` по подразбиране).
fn err_source(msg: &str) -> String {
    if let Some((_, src, _)) = split_err_msg(msg) {
        return src;
    }
    String::new()
}

/// Приблизително мапиране на грешка → VBA error number.
/// VBA има стандартни кодове (напр. 9 = subscript out of range,
/// 11 = division by zero, 5 = invalid procedure call).
fn err_to_number(msg: &str) -> i64 {
    let lower = msg.to_lowercase();
    if lower.contains("division by zero") {
        return 11;
    }
    if lower.contains("out of bounds") || lower.contains("subscript") {
        return 9;
    }
    if lower.contains("unknown procedure") || lower.contains("sub or function") {
        return 35;
    }
    // `Err#<number>|<source>|<description>`. NOTE: the number may be NEGATIVE
    // (`vbObjectError + N` = -2147220991). Measured against real Excel.
    if let Some((num, _, _)) = split_err_msg(msg) {
        if let Ok(n) = num.parse::<i64>() {
            return n;
        }
        return 1;
    }
    // Legacy format `Err#N: text`
    if let Some(rest) = msg.strip_prefix("Err#") {
        let mut num = String::new();
        for c in rest.chars() {
            if c == '-' || c.is_ascii_digit() {
                num.push(c);
            } else {
                break;
            }
        }
        if let Ok(n) = num.parse::<i64>() {
            return n;
        }
        return 1;
    }
    // "invalid" is LAST, because "invalid date literal" and others contain it.
    if lower.contains("invalid") {
        return 13;
    }
    1
}
/// Минимален регулярен израз (backtracking) — собствен, без външни crates.
///
/// **Защо собствен:** `regex` crate-ът не поддържа back-references и добавя
/// голяма зависимост; за VBA код се ползват прости patterns. Поддържаме
/// точно това, което реалният `modFunctions` ползва, плюс малко отгоре:
///
/// | Синтаксис | Значение |
/// |---|---|
/// | `.` | всеки знак (без нов ред) |
/// | `\d` `\D` `\w` `\W` `\s` `\S` | класи |
/// | `[abc]` `[a-z]` `[^abc]` | множества (с диапазони и негация) |
/// | `*` `+` `?` | 0+ / 1+ / 0-1 |
/// | `{n}` `{n,}` `{n,m}` | точно/поне/между |
/// | `^` `$` | начало/край на текста |
/// | `\b` | дума-граница |
/// | `(...)` `(?:...)` | групи (само групиране — не връщаме capture) |
/// | `\|` | алтернация |
struct MiniRegex {
    node: MiniNode,
    ignore_case: bool,
}

#[derive(Debug, Clone)]
enum MiniNode {
    /// Последователност от възли.
    Seq(Vec<MiniNode>),
    /// Алтернация `a|b`.
    Alt(Vec<MiniNode>),
    /// Повторение `inner` с минимум/максимум (`None` = безкрайно).
    Repeat {
        inner: Box<MiniNode>,
        min: usize,
        max: Option<usize>,
    },
    /// Група `( ... )` — само за приоритет.
    Group(Box<MiniNode>),
    Literal(char),
    /// Клас знаци: `negate` + списък от диапазони (или единични знаци).
    Class {
        negate: bool,
        ranges: Vec<(char, char)>,
    },
    /// Специални класове: `\d`, `\w`, `\s` (и негативните им).
    SpecialClass(char, bool),
    AnyChar,
    StartAnchor,
    EndAnchor,
    WordBoundary,
    Empty,
}

/// Едно съвпадение: начален/краен индекс (в `char`-ове) в текста.
type MatchSpan = (usize, usize);

impl MiniRegex {
    fn new(pattern: &str, ignore_case: bool) -> Result<MiniRegex, String> {
        let mut parser = MiniParser {
            chars: pattern.chars().collect(),
            pos: 0,
        };
        let node = parser.parse_alt()?;
        if parser.pos < parser.chars.len() {
            return Err(format!(
                "RegExp: unexpected character '{}' in pattern",
                parser.chars[parser.pos]
            ));
        }
        Ok(MiniRegex { node, ignore_case })
    }

    /// Има ли съвпадение във `text` (за `Test`)?
    fn is_match(&self, text: &str) -> bool {
        !self.find_all(text, false).is_empty()
    }

    /// Начална позиция (в `char`-ове) на първото съвпадение.
    fn find_from(&self, text: &[char], from: usize) -> Option<MatchSpan> {
        for start in from..=text.len() {
            if let Some(ends) = match_node(&self.node, text, start, self.ignore_case) {
                if let Some(end) = ends.iter().copied().max() {
                    return Some((start, end));
                }
            }
        }
        None
    }

    /// Всички съвпадения; `global=false` → само първото.
    fn find_all(&self, text: &str, global: bool) -> Vec<MatchSpan> {
        let chars: Vec<char> = text.chars().collect();
        let mut out = Vec::new();
        let mut start = 0usize;
        while let Some((s, e)) = self.find_from(&chars, start) {
            out.push((s, e));
            if !global {
                break;
            }
            // напредваме поне с 1, за да не зациклим при празен match
            start = if e > s { e } else { s + 1 };
            if start > chars.len() {
                break;
            }
        }
        out
    }

    fn replace(&self, text: &str, replacement: &str, global: bool) -> String {
        let chars: Vec<char> = text.chars().collect();
        let mut out = String::new();
        let mut i = 0usize;
        let spans = self.find_all(text, global);
        for (s, e) in spans {
            out.extend(&chars[i..s]);
            out.push_str(replacement);
            i = e;
        }
        out.extend(&chars[i..]);
        out
    }
}

/// Връща всички възможни крайни позиции след съвпадение на `node` от `i`.
/// Backtracking → връщаме **всички** (за да пробва родителя си разумно).
fn match_node(node: &MiniNode, text: &[char], i: usize, ic: bool) -> Option<Vec<usize>> {
    match node {
        MiniNode::Empty => Some(vec![i]),
        MiniNode::Literal(c) => {
            if i < text.len() && chars_eq(*c, text[i], ic) {
                Some(vec![i + 1])
            } else {
                None
            }
        }
        MiniNode::AnyChar => {
            if i < text.len() && text[i] != '\n' {
                Some(vec![i + 1])
            } else {
                None
            }
        }
        MiniNode::StartAnchor => (i == 0).then(|| vec![i]),
        MiniNode::EndAnchor => (i == text.len()).then(|| vec![i]),
        MiniNode::WordBoundary => {
            let prev_w = i > 0 && (text[i - 1].is_alphanumeric() || text[i - 1] == '_');
            let next_w = text
                .get(i)
                .map(|c| c.is_alphanumeric() || *c == '_')
                .unwrap_or(false);
            (prev_w != next_w).then(|| vec![i])
        }
        MiniNode::Class { negate, ranges } => {
            if i >= text.len() {
                return None;
            }
            let ch = text[i];
            let mut hit = ranges.iter().any(|(lo, hi)| in_range(*lo, *hi, ch, ic));
            if *negate {
                hit = !hit;
            }
            hit.then(|| vec![i + 1])
        }
        MiniNode::SpecialClass(c, negated) => {
            if i >= text.len() {
                return None;
            }
            let ch = text[i];
            let mut hit = match c {
                'd' => ch.is_ascii_digit(),
                'w' => ch.is_alphanumeric() || ch == '_',
                's' => ch.is_whitespace(),
                _ => false,
            };
            if *negated {
                hit = !hit;
            }
            hit.then(|| vec![i + 1])
        }
        MiniNode::Group(inner) => match_node(inner, text, i, ic),
        MiniNode::Seq(nodes) => {
            let mut positions = vec![i];
            for n in nodes {
                let mut next = Vec::new();
                for p in &positions {
                    if let Some(ends) = match_node(n, text, *p, ic) {
                        next.extend(ends);
                    }
                }
                if next.is_empty() {
                    return None;
                }
                next.sort_unstable();
                next.dedup();
                positions = next;
            }
            Some(positions)
        }
        MiniNode::Alt(options) => {
            let mut out = Vec::new();
            for opt in options {
                if let Some(ends) = match_node(opt, text, i, ic) {
                    out.extend(ends);
                }
            }
            out.sort_unstable();
            out.dedup();
            (!out.is_empty()).then_some(out)
        }
        MiniNode::Repeat { inner, min, max } => {
            let mut results: Vec<usize> = Vec::new();
            let mut frontier: Vec<usize> = vec![i];
            if *min == 0 {
                results.push(i);
            }
            let mut count = 0usize;
            let cap = max.unwrap_or(1000).min(1000);
            while count < cap && !frontier.is_empty() {
                let mut next = Vec::new();
                for p in &frontier {
                    if let Some(ends) = match_node(inner, text, *p, ic) {
                        next.extend(ends);
                    }
                }
                next.sort_unstable();
                next.dedup();
                // избягваме безкраен цикъл при празен match
                let progressed = next.iter().any(|p| !frontier.contains(p));
                if next.is_empty() || !progressed {
                    break;
                }
                count += 1;
                if count >= *min {
                    results.extend(next.iter().copied());
                }
                frontier = next;
            }
            if results.is_empty() {
                None
            } else {
                results.sort_unstable();
                results.dedup();
                Some(results)
            }
        }
    }
}

fn chars_eq(a: char, b: char, ic: bool) -> bool {
    if ic {
        a.to_lowercase().eq(b.to_lowercase())
    } else {
        a == b
    }
}

fn in_range(lo: char, hi: char, ch: char, ic: bool) -> bool {
    if lo <= ch && ch <= hi {
        return true;
    }
    if ic {
        let cl = ch.to_lowercase();
        let cu = ch.to_uppercase();
        return cl.into_iter().any(|c| lo <= c && c <= hi)
            || cu.into_iter().any(|c| lo <= c && c <= hi);
    }
    false
}

/// Парсер на regex pattern → `MiniNode` дърво.
struct MiniParser {
    chars: Vec<char>,
    pos: usize,
}

impl MiniParser {
    fn peek(&self) -> Option<char> {
        self.chars.get(self.pos).copied()
    }
    fn bump(&mut self) -> Option<char> {
        let c = self.peek();
        if c.is_some() {
            self.pos += 1;
        }
        c
    }

    /// `a|b|c`
    fn parse_alt(&mut self) -> Result<MiniNode, String> {
        let mut options = vec![self.parse_seq()?];
        while self.peek() == Some('|') {
            self.bump();
            options.push(self.parse_seq()?);
        }
        if options.len() == 1 {
            Ok(options.pop().unwrap())
        } else {
            Ok(MiniNode::Alt(options))
        }
    }

    fn parse_seq(&mut self) -> Result<MiniNode, String> {
        let mut nodes = Vec::new();
        while let Some(c) = self.peek() {
            if c == '|' || c == ')' {
                break;
            }
            let atom = self.parse_atom()?;
            let atom = self.parse_quantifier(atom)?;
            nodes.push(atom);
        }
        if nodes.is_empty() {
            Ok(MiniNode::Empty)
        } else if nodes.len() == 1 {
            Ok(nodes.pop().unwrap())
        } else {
            Ok(MiniNode::Seq(nodes))
        }
    }

    fn parse_atom(&mut self) -> Result<MiniNode, String> {
        let c = self
            .bump()
            .ok_or_else(|| "RegExp: unexpected end".to_string())?;
        Ok(match c {
            '.' => MiniNode::AnyChar,
            '^' => MiniNode::StartAnchor,
            '$' => MiniNode::EndAnchor,
            '(' => {
                // `(?:` → non-capturing група
                if self.peek() == Some('?') {
                    self.bump();
                    if self.peek() == Some(':') {
                        self.bump();
                    }
                }
                let inner = self.parse_alt()?;
                if self.bump() != Some(')') {
                    return Err("RegExp: missing ')'".to_string());
                }
                MiniNode::Group(Box::new(inner))
            }
            '[' => self.parse_class()?,
            '\\' => self.parse_escape()?,
            _ => MiniNode::Literal(c),
        })
    }

    fn parse_class(&mut self) -> Result<MiniNode, String> {
        let negate = if self.peek() == Some('^') {
            self.bump();
            true
        } else {
            false
        };
        let mut ranges: Vec<(char, char)> = Vec::new();
        let mut first = true;
        loop {
            let c = match self.bump() {
                Some(c) => c,
                None => return Err("RegExp: missing ']'".to_string()),
            };
            if c == ']' && !first {
                break;
            }
            first = false;
            let lo = if c == '\\' {
                match self.bump() {
                    Some('d') => {
                        ranges.push(('0', '9'));
                        continue;
                    }
                    Some('w') => {
                        ranges.push(('a', 'z'));
                        ranges.push(('A', 'Z'));
                        ranges.push(('0', '9'));
                        ranges.push(('_', '_'));
                        continue;
                    }
                    Some('s') => {
                        ranges.push((' ', ' '));
                        ranges.push(('\t', '\t'));
                        continue;
                    }
                    Some(other) => (other, other),
                    None => return Err("RegExp: unfinished escape".to_string()),
                }
            } else {
                (c, c)
            };
            // диапазон `a-z` (но не `-]`)
            if self.peek() == Some('-') {
                let save = self.pos;
                self.bump();
                match self.bump() {
                    Some(hi) if hi != ']' => {
                        ranges.push((lo.0, hi));
                        continue;
                    }
                    _ => {
                        self.pos = save;
                    }
                }
            }
            ranges.push((lo.0, lo.0));
        }
        Ok(MiniNode::Class { negate, ranges })
    }

    fn parse_quantifier(&mut self, atom: MiniNode) -> Result<MiniNode, String> {
        let (min, max) = match self.peek() {
            Some('*') => {
                self.bump();
                (0, None)
            }
            Some('+') => {
                self.bump();
                (1, None)
            }
            Some('?') => {
                self.bump();
                (0, Some(1))
            }
            Some('{') => {
                self.bump();
                let mut num = String::new();
                while let Some(d) = self.peek() {
                    if d.is_ascii_digit() {
                        num.push(d);
                        self.bump();
                    } else {
                        break;
                    }
                }
                let min: usize = num.parse().map_err(|_| "RegExp: bad '{n}'".to_string())?;
                let max = if self.peek() == Some(',') {
                    self.bump();
                    let mut num2 = String::new();
                    while let Some(d) = self.peek() {
                        if d.is_ascii_digit() {
                            num2.push(d);
                            self.bump();
                        } else {
                            break;
                        }
                    }
                    if num2.is_empty() {
                        None
                    } else {
                        Some(
                            num2.parse::<usize>()
                                .map_err(|_| "RegExp: bad '{n,m}'".to_string())?,
                        )
                    }
                } else {
                    Some(min)
                };
                if self.bump() != Some('}') {
                    return Err("RegExp: missing '}'".to_string());
                }
                (min, max)
            }
            _ => return Ok(atom),
        };
        // lazy `*?` — приемаме го, но се държим greedy (за нашия код е ок)
        if self.peek() == Some('?') {
            self.bump();
        }
        Ok(MiniNode::Repeat {
            inner: Box::new(atom),
            min,
            max,
        })
    }

    fn parse_escape(&mut self) -> Result<MiniNode, String> {
        let c = self
            .bump()
            .ok_or_else(|| "RegExp: unfinished escape".to_string())?;
        Ok(match c {
            'd' => MiniNode::SpecialClass('d', false),
            'D' => MiniNode::SpecialClass('d', true),
            'w' => MiniNode::SpecialClass('w', false),
            'W' => MiniNode::SpecialClass('w', true),
            's' => MiniNode::SpecialClass('s', false),
            'S' => MiniNode::SpecialClass('s', true),
            'b' => MiniNode::WordBoundary,
            'n' => MiniNode::Literal('\n'),
            'r' => MiniNode::Literal('\r'),
            't' => MiniNode::Literal('\t'),
            other => MiniNode::Literal(other),
        })
    }
}

/// Разбива `With`-relative member път (`font.Bold`, `Cells(1, 1).EntireRow.Row`)
/// на сегменти `(име, аргументи)`. Аргументите са под формата на tokens от
/// парсера: `"A1:B5"` (с кавички), `1`, `217`, `True`…  → виж
/// [`parse_literal_token`].
fn split_member_path(path: &str) -> Vec<(String, Vec<String>)> {
    let mut out: Vec<(String, Vec<String>)> = Vec::new();
    let mut name = String::new();
    let mut args: Vec<String> = Vec::new();
    let mut chars = path.chars().peekable();
    let flush_name = |out: &mut Vec<(String, Vec<String>)>, name: &mut String| {
        if !name.is_empty() {
            out.push((std::mem::take(name), Vec::new()));
        }
    };
    while let Some(c) = chars.next() {
        match c {
            '.' => {
                if !args.is_empty() || name.contains('(') {
                    let seg_name = std::mem::take(&mut name);
                    out.push((seg_name, std::mem::take(&mut args)));
                } else {
                    flush_name(&mut out, &mut name);
                }
            }
            '(' => {
                // Аргументи — събираме до съответната `)`.
                let mut cur = String::new();
                let mut depth = 1;
                let mut q = false;
                while let Some(ch) = chars.next() {
                    match ch {
                        '"' => {
                            q = !q;
                            cur.push('"');
                        }
                        '(' if !q => {
                            depth += 1;
                            cur.push(ch);
                        }
                        ')' if !q => {
                            depth -= 1;
                            if depth == 0 {
                                break;
                            }
                            cur.push(ch);
                        }
                        ',' if !q && depth == 1 => {
                            args.push(std::mem::take(&mut cur));
                        }
                        _ => cur.push(ch),
                    }
                }
                if !cur.is_empty() || !args.is_empty() {
                    args.push(cur);
                }
            }
            _ => name.push(c),
        }
    }
    if !args.is_empty() || !name.is_empty() {
        out.push((name, args));
    }
    out
}

/// Превръща литерал от `With`-member път (`"A1:B5"`, `1`, `True`) в `VbaValue`.
/// Всичко, което не е литерал, става `Empty`.
fn parse_literal_token(tok: &str) -> VbaValue {
    let t = tok.trim();
    if t.is_empty() || t == "?" {
        return VbaValue::Empty;
    }
    if t.len() >= 2 && t.starts_with('"') && t.ends_with('"') {
        return VbaValue::Str(t[1..t.len() - 1].replace("\"\"", "\""));
    }
    if t.eq_ignore_ascii_case("true") {
        return VbaValue::Bool(true);
    }
    if t.eq_ignore_ascii_case("false") {
        return VbaValue::Bool(false);
    }
    if let Ok(n) = t.parse::<i64>() {
        return VbaValue::Int(n);
    }
    if let Ok(f) = t.parse::<f64>() {
        return VbaValue::Float(f);
    }
    VbaValue::Empty
}
/// Кой `VbMsgBoxResult` връща `MsgBox` за даден `buttons` набор.
///
/// Microsoft (`MsgBox` function, „Settings“): **първата** група от стойности
/// (0–5) определя кои бутони се показват; останалите групи (16/32/48/64
/// икона, 256/512/768 default, 4096/65536 модалност) **не променят** кой код
/// се връща. Затова маскираме само `buttons And 7`.
///
/// | `buttons And 7` | Диалог | Първи бутон | Връща |
/// |---|---|---|---|
/// | 0 | OK | OK | `vbOK` = 1 |
/// | 1 | OK / Cancel | OK | `vbOK` = 1 |
/// | 2 | Abort / Retry / Ignore | Abort | `vbAbort` = 3 |
/// | 3 | Yes / No / Cancel | Yes | `vbYes` = 6 |
/// | 4 | Yes / No | Yes | `vbYes` = 6 |
/// | 5 | Retry / Cancel | Retry | `vbRetry` = 4 |
/// | друга | — | — | `vbOK` = 1 (защитна стойност) |
///
/// **Защо първият бутон:** диалог няма кой да натисне в конзола.
/// Важното е, че `If MsgBox("…", vbYesNo) = vbYes Then` вече е **True**,
/// както в Excel с натиснат Yes — а не тихо `False` (преди се връщаше
/// винаги `1`).
fn msgbox_first_button(buttons: i64) -> i64 {
    match buttons & 7 {
        2 => 3,     // vbAbort
        3 | 4 => 6, // vbYes
        5 => 4,     // vbRetry
        _ => 1,     // vbOK (0 = vbOKOnly, 1 = vbOKCancel)
    }
}

/// Изпълнява source и връща готов `Interp` (за тестове и библиотека).
pub fn run_source(src: &str) -> VbaResult<Interp> {
    let mut interp = Interp::new();
    interp.load(src)?;
    Ok(interp)
}

/// Реже конкатениран VBA проект на отделни модули.
///
/// Граници:
/// * `VERSION 1.0 CLASS` — начало на **клас** (`.cls`). Това е първият ред на
///   `.cls`, а `parser::parse` го разпознава като клас само когато е на
///   първия ред на входа — затова сегментът трябва да започва точно там.
/// * `Attribute VB_Name = "Име"` — начало на модул, **освен** когато
///   сегментът, който тече, вече е клас (тогава това е `VB_Name` на класа).
///
/// **Всичко преди първата граница е един модул** — така `.vba` файл без
/// `Attribute` (обикновен тестов файл) продължава да работи.
///
/// Защо и двете: `.bas`, предхождащ `.cls` в конкатенацията, даваше
/// `expected Sub/Function/Property, got Keyword(Version)` — `VERSION` е
/// в средата на входа, а `parse` го чака само на първия ред.
pub fn split_modules(src: &str) -> Vec<&str> {
    let mut starts: Vec<usize> = Vec::new();
    let mut offset = 0usize;
    // Състояние на текущия сегмент:
    //   * не сме в клас → всеки `Attribute VB_Name` започва нов модул;
    //   * в клас, чието име още не е видяно → следващият `Attribute VB_Name`
    //     е **този на класа** (част от сегмента);
    //   * след това → следващият `Attribute VB_Name` започва нов модул.
    let mut in_class = false;
    let mut class_name_seen = false;

    for line in src.split_inclusive('\n') {
        let t = line.trim_start().to_ascii_lowercase();
        if t.starts_with("version 1.0 class") {
            starts.push(offset);
            in_class = true;
            class_name_seen = false;
        } else if t.starts_with("attribute vb_name") {
            if in_class && !class_name_seen {
                class_name_seen = true;
            } else {
                starts.push(offset);
                in_class = false;
                class_name_seen = false;
            }
        }
        offset += line.len();
    }
    if starts.is_empty() {
        return vec![src];
    }
    // Първият сегмент започва от 0, за да не се загуби нищо пред първата
    // граница (напр. заглавен коментар на файла или `Option Explicit`).
    starts[0] = 0;
    let mut out = Vec::with_capacity(starts.len());
    for i in 0..starts.len() {
        let end = starts.get(i + 1).copied().unwrap_or(src.len());
        out.push(&src[starts[i]..end]);
    }
    out
}

#[cfg(test)]
mod split_modules_tests {
    use super::split_modules;

    #[test]
    fn three_modules_are_separated() {
        let src = "Attribute VB_Name = \"modFx\"\nSub A()\nEnd Sub\nAttribute VB_Name = \"main\"\nSub B()\nEnd Sub\n";
        let segs = split_modules(src);
        assert_eq!(segs.len(), 2, "segs = {:?}", segs);
        assert!(segs[0].contains("modFx"));
        assert!(segs[1].contains("main"));
    }

    #[test]
    fn class_segment_starts_at_version_line() {
        let src = "Attribute VB_Name = \"modFx\"\nSub A()\nEnd Sub\nVERSION 1.0 CLASS\nBEGIN\nEND\nAttribute VB_Name = \"CostBook\"\nSub B()\nEnd Sub\nAttribute VB_Name = \"main\"\nSub C()\nEnd Sub\n";
        let segs = split_modules(src);
        assert_eq!(segs.len(), 3, "segs = {:#?}", segs);
        assert!(segs[1].starts_with("VERSION"), "segs[1] = {:?}", segs[1]);
        assert!(segs[1].contains("CostBook"));
        assert!(segs[2].contains("Sub C"));
    }

    #[test]
    fn single_module_without_attribute_stays_whole() {
        let src = "Sub Main()\nEnd Sub\n";
        assert_eq!(split_modules(src).len(), 1);
    }
}
