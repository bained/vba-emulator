//! **Линтер** — предварителна проверка на VBA код ПРЕДИ инжектиране в Excel.
//!
//! ## Защо съществува
//!
//! Всеки път, когато реален Excel отхвърли код, който нашият емулатор е приел,
//! това е пропуск в проверката. Затова всички такива открития се превръщат в
//! правило тук — за да ги хващаме **преди** Excel.
//!
//! ## Правила (всяко е от реален Excel експеримент)
//!
//! | ID | Правило | Какво казва Excel |
//! |----|---------|-------------------|
//! | L1 | `Type`/`Enum`/`Dim`/`Const` след процедура | `Only comments may appear after End Sub` |
//! | L2 | Недекларирана променлива при `Option Explicit` | `Variable not defined` |
//! | L3 | `1 / 0` с литерали | `Division by zero` (**compile-time!**) |
//! | L4 | `Dim n As Integer` с литерал извън диапазона | `Constant expression not representable` |
//! | L5 | `Public Type` в стандартен `.bas` | runtime `0x800A9C68` през COM |
//! | L6 | `Resume` без `On Error` | `Resume without error` |
//! | L7 | Липсва `Option Explicit` | (warning, не блокира) |
//! | L13 | Извикване с по-малко аргументи от задължителните | `Argument not optional` |
//!
//! ## Употреба
//!
//! ```ignore
//! let module = vba_emulator::parser::parse(&src)?;
//! for issue in vba_emulator::lint::lint(&module, &src) {
//!     println!("{}", issue);   // "ERROR L3 (line 5): ..."
//! }
//! ```

use crate::ast::{Expr, Module, Stmt};

/// Колко сериозно е проблемът.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub enum Severity {
    /// Excel ще приеме кода, но е лоша практика.
    Warning,
    /// Excel ще **отхвърли** кода (compile или runtime грешка).
    Error,
}

impl Severity {
    pub fn as_str(self) -> &'static str {
        match self {
            Severity::Warning => "WARN ",
            Severity::Error => "ERROR",
        }
    }
}

/// Един намерен проблем.
#[derive(Debug, Clone, PartialEq)]
pub struct Issue {
    /// Код на правилото (`L1`, `L2`, …).
    pub code: &'static str,
    pub severity: Severity,
    /// Ред в изходния код (1-based). 0 = неизвестен.
    pub line: usize,
    pub message: String,
}

impl std::fmt::Display for Issue {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        if self.line > 0 {
            write!(
                f,
                "{} {} (line {}): {}",
                self.severity.as_str(),
                self.code,
                self.line,
                self.message
            )
        } else {
            write!(
                f,
                "{} {}: {}",
                self.severity.as_str(),
                self.code,
                self.message
            )
        }
    }
}

/// Проверява парснатия модул и връща всички намерени проблеми (без L7).
///
/// **ВНИМАНИЕ:** текстовите правила (L3, L9, L10) НЕ са тук — те са в
/// [`lint_source`], защото трябва да работят и когато `parse` гръмне.
/// За пълна проверка:
/// `lint_source(src)` + `parse(src)` + `lint(&module, src)`.
pub fn lint(module: &Module, src: &str) -> Vec<Issue> {
    let mut issues = Vec::new();
    lint_type_enum_order(module, &mut issues);
    lint_missing_arguments(module, &mut issues, &[]);
    lint_public_type_in_bas(module, &mut issues);
    lint_public_enum_in_bas(module, &mut issues);
    lint_integer_overflow(module, &mut issues);
    lint_resume_without_error(module, &mut issues);
    if module.has_option_explicit {
        lint_undeclared_variables(module, &mut issues);
    }
    let _ = src;
    issues.sort_by(|a, b| a.line.cmp(&b.line).then(a.code.cmp(b.code)));
    issues
}

/// **R23** (T212, 2026-12-24): L13 проверява и процедури, дефинирани в **други
/// модули на същия проект**.
///
/// `--lint` вижда един файл, значи `Victim(1)` при `Victim` в `modA.bas` минаваше
/// без нито един ред — а Excel дава *Argument not optional*. Точно този клас
/// бъг (решението иска целия проект) е описан в `_FIXED.md` като B16 за
/// `Stmt::ExprStmt`.
///
/// `other` са параметрите на останалите процедури: `(име, параметри,
/// has_param_array, param_optional, param_defaults)`. Имената се третират
/// **без значение на регистъра** — в VBA това е същото име; дублирано име в
/// два модула вече е L12 и тук се пропуска (първото печели).
///
/// Работи като `lint`, но L13 вижда целия проект.
pub fn lint_in_project(
    module: &Module,
    src: &str,
    other: &[crate::ast::ProcedureDef],
) -> Vec<Issue> {
    let mut issues = Vec::new();
    lint_type_enum_order(module, &mut issues);
    lint_missing_arguments(module, &mut issues, other);
    lint_public_type_in_bas(module, &mut issues);
    lint_public_enum_in_bas(module, &mut issues);
    lint_integer_overflow(module, &mut issues);
    lint_resume_without_error(module, &mut issues);
    if module.has_option_explicit {
        lint_undeclared_variables(module, &mut issues);
    }
    let _ = src;
    issues.sort_by(|a, b| a.line.cmp(&b.line).then(a.code.cmp(b.code)));
    issues
}

/// **Измерено в реален Excel (ProbeLen2.bas + грешка от потребителя):**
///
/// ```vb
/// Len("ABCDE")   ' ✅ 5
/// Len(sv)        ' ✅ 5, sv е String
/// Len(v)         ' ✅ 5/2/4 — v е Variant (низ / число / bool)
/// Len(42)        ' ❌ COMPILE ERROR — число ЛИТЕРАЛ
/// ```
///
/// **Защо:** `Len` приема `String` или `Variant`. Числов **литерал** кара
/// компилатора да не знае дали е `Len(String)` или размер на тип →
/// `Ambiguous name detected` / `Type mismatch`.
///
/// Нашият емулатор приемаше `Len(42)` и връщаше `2` (дължината на `"42"`).
/// **Поправката е в линтера**, не в `bi_len` — стойностите са верни,
/// граматиката е грешна.
fn lint_len_numeric_literal(src: &str, out: &mut Vec<Issue>) {
    for (idx, line) in src.lines().enumerate() {
        let code = strip_comment(line);
        if let Some(pos) = find_len_numeric_literal(code) {
            out.push(Issue {
                code: "L11",
                severity: Severity::Error,
                line: idx + 1,
                message: format!(
                    "`Len()` with a numeric LITERAL is a COMPILE ERROR in Excel (measured) \
                     at position {}. `Len` accepts `String` or `Variant`. \
                     Try `Len(CStr(42))` or assign to a Variant.",
                    pos
                ),
            });
        }
    }
}

/// Търси `Len(<число>)` в реда. Връща позицията на `Len`.
///
/// Пропуска `Len("...")` (низ) и `Len(идентификатор)` (Variant/String) —
/// измерено, те са валидни.
///
/// **⚠️ Тук е имало ПАНИКА (T212, 2026-12-25).** Функцията мешаваше **байтове**
/// от `code.as_bytes()` с **индекси в `lower`**. `to_lowercase()` не запазва
/// дължината: `'İ'` (UTF-8, 2 байта) става `"i\u{307}"` (3 байта), а
/// `byte 1` в средата на UTF-8 символ не е граница на символ →
/// `lower[i..]` паниква. Сработи на реален вход: **UTF-8 BOM** (EF BB BF),
/// **кирилска идентификация/идентификатор** и всеки низ с `İ`.
///
/// Сега се работи на **`char_indices()`** — индексът винаги е граница на
/// символ, а тестът сравнява с `eq_ignore_ascii_case`, за да не зависи от
/// дължината на долния регистър.
fn find_len_numeric_literal(code: &str) -> Option<usize> {
    let chars: Vec<(usize, char)> = code.char_indices().collect();
    // Маска: `true` = вътре в низ (не анализираме).
    // ВАЖНО: без това `"Len(42)"` в низ дава фалшив L11.
    let mut in_str = vec![false; chars.len()];
    {
        let mut s = false;
        for (k, (_, c)) in chars.iter().enumerate() {
            if *c == '"' {
                s = !s;
                in_str[k] = true; // самата кавичка също е „в низ"
            } else if s {
                in_str[k] = true;
            }
        }
    }
    let at = |k: usize| -> Option<char> { chars.get(k).map(|(_, c)| *c) };
    // `Len` започва на позиция k, ако следващите 3 знака са l/e/n (без
    // значение от регистъра) и преди тях няма част от идентификатор.
    for k in 0..chars.len() {
        if in_str[k] {
            continue;
        }
        let Some(c0) = at(k) else { continue };
        if !c0.eq_ignore_ascii_case(&'l') {
            continue;
        }
        let (Some(c1), Some(c2)) = (at(k + 1), at(k + 2)) else {
            continue;
        };
        if !c1.eq_ignore_ascii_case(&'e') || !c2.eq_ignore_ascii_case(&'n') {
            continue;
        }
        // Граница: `Len` трябва да е цяла дума (предишният знак не е част от име).
        if k > 0 {
            let prev = chars[k - 1].1;
            if prev.is_alphanumeric() || prev == '_' {
                continue;
            }
        }
        let mut p = k + 3;
        // Типов суфикс `Len$` и разстояния.
        if at(p) == Some('$') {
            p += 1;
        }
        while at(p).is_some_and(|c| c == ' ' || c == '\t') {
            p += 1;
        }
        if at(p) != Some('(') {
            continue;
        }
        p += 1;
        while at(p).is_some_and(|c| c == ' ' || c == '\t') {
            p += 1;
        }
        // След `(` трябва да има ЦИФРА (за да е литерал).
        let digit = at(p).is_some_and(|c| c.is_ascii_digit())
            || (at(p) == Some('-') && at(p + 1).is_some_and(|c| c.is_ascii_digit()));
        if digit {
            return Some(chars[k].0);
        }
    }
    None
}

/// Има ли грешки (`Severity::Error`)? Удобно за CLI/CI gate.
pub fn has_errors(issues: &[Issue]) -> bool {
    issues.iter().any(|i| i.severity == Severity::Error)
}

/// Проверки, които **НЕ изискват parse** — работят върху текста.
///
/// Това е важно, защото част от грешките (L9/L10) карат **parser-а** да
/// гръмне. Ако викаме само `lint()`, потребителят вижда общ parse error
/// вместо точното правило.
///
/// Ред на извикване в CLI:
/// 1. `lint_source(&src)` → показва L3, L9, L10, L11 (дори при parse грешка)
/// 2. `parse(&src)` → ако мине, `lint(&module, &src)` за AST-базираните
pub fn lint_source(src: &str) -> Vec<Issue> {
    let mut issues = Vec::new();
    lint_literal_division_by_zero(src, &mut issues);
    lint_print_file_comma(src, &mut issues);
    lint_print_file_empty(src, &mut issues);
    lint_len_numeric_literal(src, &mut issues);
    issues.sort_by(|a, b| a.line.cmp(&b.line).then(a.code.cmp(b.code)));
    issues
}

/// Предупреждение за липсващ `Option Explicit` (не е грешка).
pub fn missing_option_explicit(module: &Module, src: &str) -> Option<Issue> {
    if module.has_option_explicit || src.lines().count() < 10 {
        return None;
    }
    Some(Issue {
        code: "L7",
        severity: Severity::Warning,
        line: 1,
        message: "missing `Option Explicit` - typos in names will not be caught".to_string(),
    })
}

// ---------------------------------------------------------------------------
// L1: Type/Enum преди процедурите
// ---------------------------------------------------------------------------

fn lint_type_enum_order(module: &Module, out: &mut Vec<Issue>) {
    let Some(first_proc) = module.first_proc_line else {
        return;
    };
    for &line in &module.type_enum_lines {
        if line > first_proc {
            out.push(Issue {
                code: "L1",
                severity: Severity::Error,
                line,
                message: format!(
                    "`Type`/`Enum` appears after the first procedure (line {}). Excel says \
                     \"Only comments may appear after End Sub\". Move it to the top.",
                    first_proc
                ),
            });
        }
    }
    // R18 (измерено 2026-12-24 в Excel 16.0): същото важи и за
    // module-level `Dim` / `Const` / `Public|Private` променлива.
    //
    // ```vb
    // Sub Main()
    // End Sub
    // Public Const LATE_CONST As Long = 27   ' ❌ Excel: compile error
    // ```
    //
    // Емулаторът 1.0.4 приемаше това и `--lint` казваше OK, а Excel отказва
    // с *Only comments may appear after End Sub, End Function, or End
    // Property* → модален диалог, който COM не вижда. Затова се хваща тук.
    for &line in &module.decl_lines {
        if line > first_proc {
            out.push(Issue {
                code: "L1",
                severity: Severity::Error,
                line,
                message: format!(
                    "a module-level declaration (`Dim`/`Const`/`Public`/`Private`) appears \
                     after the first procedure (line {}). Excel says \
                     \"Only comments may appear after End Sub\". Move it to the top.",
                    first_proc
                ),
            });
        }
    }
}

// ---------------------------------------------------------------------------
// L13: извикване с по-малко аргументи от задължителните
// ---------------------------------------------------------------------------

/// Аргументите на едно извикване, както ги вижда линтерът: за всяка
/// **позиция** на параметъра — има ли стойност.
///
/// * `slots` — по позиция; `true` = има стойност. Именуван аргумент се
///   разполага на позицията на своя параметър (`Foo(b:=2)` при `Sub Foo(a, b)`
///   заема позиция 1), значи `slots.len()` е най-високата заета позиция.
/// * Named аргумент, чието име не съвпада с нито един параметър, означава, че
///   извикването най-вероятно не е за тази процедура (COM метод със същото
///   име). Тогава `None` — **не се съди**: фалшивият положителен е по-скъп от
///   пропуснат бъг, защото чупи доверието в `--lint`.
///
/// **Защо не „брой аргументи < брой задължителни":** тогава `Two , 2`
/// (пропуснат първи, подаден втори) се брои за 1 аргумент, а `Two 1, 2` при
/// `Sub Two(a, b, c)` минава, макар `c` да липсва. Excel гледа **позициите**.
fn call_slots(args: &[Expr], params: &[String]) -> Option<Vec<bool>> {
    let mut slots: Vec<bool> = Vec::with_capacity(args.len());
    let mut unknown_named = false;
    for a in args {
        match a {
            Expr::Named { name, .. } => {
                let at = params
                    .iter()
                    .position(|p| p.to_lowercase() == name.to_lowercase());
                match at {
                    Some(i) => {
                        if slots.len() <= i {
                            slots.resize(i + 1, false);
                        }
                        slots[i] = true;
                    }
                    None => unknown_named = true,
                }
            }
            // Празна позиция (`Foo a, , b`) — пази мястото си, но не е стойност.
            // Изрично написаното `Empty` стига тук като `Expr::Named` (виж
            // `parser::parse_call_arg_here`), затова не се бърка с празна позиция.
            Expr::Empty => slots.push(false),
            _ => slots.push(true),
        }
    }
    if unknown_named {
        return None;
    }
    Some(slots)
}

/// **Измерено в реален Excel 16.0 (2026-12-24):**
///
/// ```vb
/// Private Sub Two(ByVal a As Long, ByVal b As Long)
/// End Sub
///
/// Two 1        ' ❌ COMPILE ERROR: "Argument not optional"
/// ```
///
/// Емулаторът 1.0.4 приемаше `Two 1`: липсващият `b` ставаше `Empty` и
/// грешката излизаше по-късно, на съвсем друго място — или никога.
///
/// **Правило:** параметър, който **не е** `Optional` и **не е** `ParamArray`,
/// трябва да получи стойност — на своята позиция или по име. Проверява се
/// всяко извикване в модула: `Sub`-извикване (`Two 1`), извикване-израз
/// (`x = Two(1)`), във всяко вложено блокче, в `With` блок, в `Case` израз.
///
/// ⚠️ **Какво НЕ се проверява** (за да няма фалшиви положителни — те са
/// по-скъпи от пропуснат бъг, защото чупят доверието в `--lint`):
///   * име с точка (`obj.Method`, `Me.Hide`, `Err.Raise`) — това е член, не
///     процедура от този модул;
///   * `Foo(...)` върху променлива-масив (`arr(i)` е `Expr::Call{"arr"}`) или
///     върху име, което не е процедура в този модул (процедура от друг модул,
///     вградена функция);
///   * извикване със named аргумент, чието име не съществува при процедурата
///     (значи не е тя).
///
/// `Property Get` не се брои: `Name(args)` е четене на свойство
/// (`usrMeas(7)` — виж `tests/parser_features.rs::optional_param_with_default_value`).
fn lint_missing_arguments(
    module: &Module,
    out: &mut Vec<Issue>,
    other: &[crate::ast::ProcedureDef],
) {
    if module.procedures.is_empty() {
        return;
    }
    // Име → процедурата, която трябва да се извика с аргументи.
    // `Sub` и `Function` — да; `Property Get` — не.
    let mut procs: std::collections::HashMap<&str, &crate::ast::ProcedureDef> =
        std::collections::HashMap::new();
    for p in &module.procedures {
        if p.name == crate::parser::MODULE_FIELD_MARKER {
            continue;
        }
        if p.kind == crate::ast::ProcedureKind::PropertyGet {
            continue;
        }
        procs.insert(p.name.as_str(), p);
    }
    // Процедури от ДРУГИТЕ модули на проекта (R23). Само за търсене, когато
    // името не е в този модул — локалното определение печели.
    let mut foreign: std::collections::HashMap<&str, &crate::ast::ProcedureDef> =
        std::collections::HashMap::new();
    for p in other {
        if p.kind == crate::ast::ProcedureKind::PropertyGet {
            continue;
        }
        foreign.entry(p.name.as_str()).or_insert(p);
    }
    if procs.is_empty() && foreign.is_empty() {
        return;
    }

    for (idx, p) in module.procedures.iter().enumerate() {
        // Ред на самата процедура — резервен вариант за извикване-израз, за
        // което AST-ът не пази ред на израза.
        let host_line = module.proc_lines.get(idx).copied();
        walk_exprs_in_body(&p.body, &mut |e, inherited| {
            let (name, args) = match e {
                Expr::Call { name, args } => (name, args),
                _ => return,
            };
            // Локалното определение печели; иначе — от друг модул (R23).
            let (def, is_foreign) = match procs.get(name.as_str()) {
                Some(d) => (*d, false),
                None => match foreign.get(name.as_str()) {
                    Some(d) => (*d, true),
                    None => return,
                },
            };
            let Some(slots) = call_slots(args, &def.params) else {
                return;
            };
            // `ParamArray` събира всичко от своята позиция нататък, значи
            // „липсва" може да е само преди него.
            let pa_index = if def.has_param_array {
                def.params.len().checked_sub(1)
            } else {
                None
            };
            let missing: Vec<String> = def
                .params
                .iter()
                .enumerate()
                .filter(|(i, _)| Some(*i) != pa_index)
                .filter(|(i, _)| !slots.get(*i).copied().unwrap_or(false))
                .filter(|(i, _)| !def.param_optional.get(*i).copied().unwrap_or(false))
                .filter(|(i, _)| {
                    !def.param_defaults
                        .get(*i)
                        .map(|d| d.is_some())
                        .unwrap_or(false)
                })
                .map(|(_, n)| n.clone())
                .collect();
            if missing.is_empty() {
                return;
            }
            out.push(Issue {
                code: "L13",
                severity: Severity::Error,
                // Редът: statement-извикването носи своя; извикване-израз няма
                // ред в AST-а, затова ползваме реда на обграждащия `If` или
                // на процедурата-домакин (съобщението носи името ѝ).
                line: inherited.or(host_line).filter(|l| *l > 0).unwrap_or(0),
                message: format!(
                    "`{}` is called without required parameter(s) `{}` - Excel says \
                     \"Argument not optional\" (measured 2026-12-24). In `{}`.{}",
                    name,
                    missing.join("`, `"),
                    p.name,
                    if is_foreign {
                        " Its definition is in another module of this project."
                    } else {
                        ""
                    }
                ),
            });
        });
    }
    // Едно и също извикване може да се види два пъти (напр. `ExprStmt` и
    // аргумент на statement) — брои се веднъж.
    out.sort_by(|a, b| a.code.cmp(b.code).then(a.message.cmp(&b.message)));
    out.dedup_by(|a, b| a.code == b.code && a.line == b.line && a.message == b.message);
}

// ---------------------------------------------------------------------------
// L5: Public Type в стандартен модул
// ---------------------------------------------------------------------------

/// `Public Type` в стандартен `.bas` → runtime `0x800A9C68` през COM.
fn lint_public_type_in_bas(module: &Module, out: &mut Vec<Issue>) {
    if module.is_class {
        return; // в .cls е позволено
    }
    for (name, is_public) in &module.udt_visibility {
        if *is_public {
            out.push(Issue {
                code: "L5",
                severity: Severity::Error,
                line: 0,
                message: format!(
                    "`Public Type {}` in a standard `.bas` - Excel gives runtime \
                     0x800A9C68 през COM. Ползвай `Private Type`.",
                    name
                ),
            });
        }
    }
}

// ---------------------------------------------------------------------------
// L8: `Public Enum` в стандартен `.bas` — Excel ВИСИ при COM Run
// ---------------------------------------------------------------------------

/// Реален експеримент (2026-12-21): `.bas` с `Public Enum` → Excel отваря
/// VBE диалог и `Application.Run` през COM **виси вечно** (не грешка —
/// по-лошо). `Private Enum` работи нормално.
///
/// В `.cls` (class module) `Public Enum` е позволено.
fn lint_public_enum_in_bas(module: &Module, out: &mut Vec<Issue>) {
    if module.is_class {
        return;
    }
    for (name, is_public) in &module.enum_visibility {
        if *is_public {
            out.push(Issue {
                code: "L8",
                severity: Severity::Error,
                line: 0,
                message: format!(
                    "`Public Enum {}` in a standard `.bas` - real Excel HANGS on \
                     `Application.Run` през COM (отваря VBE диалог). Ползвай `Private Enum`.",
                    name
                ),
            });
        }
    }
}
// ---------------------------------------------------------------------------
// L9: `Print #f, a, b` — запетая между аргументите → Excel COMPILE ERROR
// L10: `Print #f` без аргументи → Excel COMPILE ERROR
// ---------------------------------------------------------------------------

/// **Измерено в реален Excel 16.0 (2026-12-21):**
///
/// ```vb
/// Print #f, "A", "B"   ' ❌ COMPILE ERROR
/// Print #f             ' ❌ COMPILE ERROR
/// Print #f, "A"; "B"   ' ✅ → "AB"
/// ```
///
/// Причината: `Debug.Print` приема `,` (табулация), но **`Print #` (файл) не**.
/// Разликата е в обекта: `Debug` е object, `#f` е file number.
///
/// Линтерът хваща това върху **текста**, преди parser-а, за да даде ясно
/// съобщение вместо общ parse error.
fn lint_print_file_comma(src: &str, out: &mut Vec<Issue>) {
    for (idx, line) in src.lines().enumerate() {
        let Some(after) = print_file_after_hash(line) else {
            continue;
        };
        // Проверяваме дали има `,` между аргументите (извън низове и скоби).
        if has_comma_between_args(after) {
            out.push(Issue {
                code: "L9",
                severity: Severity::Error,
                line: idx + 1,
                message: "`Print #` with a comma between arguments is a COMPILE ERROR in \
                          Excel (проверено). За разлика от `Debug.Print`, файловият \
                          `Print #` приема САМО `;`. Той залепва стойностите без \
                          separator: `Print #f, \"A\"; \"B\"` writes `AB`."
                    .to_string(),
            });
        }
    }
}

/// `Print #f` без аргументи.
fn lint_print_file_empty(src: &str, out: &mut Vec<Issue>) {
    for (idx, line) in src.lines().enumerate() {
        let trimmed = strip_comment(line).trim().to_string();
        // Случаи: `Print #f` (нищо след), `Print #f,` (само запетая).
        let lower = trimmed.to_lowercase();
        if !lower.starts_with("print #") {
            continue;
        }
        // Отрязваме `Print #` и номера (`f` или `1`).
        let rest = &trimmed[7..]; // след "print #"
        let rest = rest.trim_start();
        let rest = trim_file_number(rest);
        let rest = rest.trim_start();
        if rest.is_empty() {
            out.push(Issue {
                code: "L10",
                severity: Severity::Error,
                line: idx + 1,
                message: "`Print #f` with no arguments is a COMPILE ERROR in Excel (measured). \
                          За празен ред ползвай `Print #f, \"\"`."
                    .to_string(),
            });
        }
    }
}

/// Ако редът е `Print #...`, връща текста след `#` (номера). Иначе `None`.
///
/// **Важно:** НЕ хваща `Debug.Print` — там `#` не следва веднага.
fn print_file_after_hash(line: &str) -> Option<&str> {
    let code = strip_comment(line);
    let trimmed = code.trim_start();
    let lower = trimmed.to_lowercase();
    // Търсим `print` в началото (без `debug.`).
    if !lower.starts_with("print") {
        return None;
    }
    // След `print` трябва да има `#` (с произволно разстояние).
    let after_word = &trimmed[5..];
    let after_ws = after_word.trim_start();
    if !after_ws.starts_with('#') {
        return None;
    }
    Some(&after_ws[1..])
}

/// Маха `'...` коментар (но не вътре в низ).
fn strip_comment(line: &str) -> &str {
    let bytes = line.as_bytes();
    let mut in_str = false;
    let mut i = 0;
    while i < bytes.len() {
        let c = bytes[i];
        if c == b'"' {
            in_str = !in_str;
        } else if c == b'\'' && !in_str {
            return &line[..i];
        }
        i += 1;
    }
    line
}

/// Изяжда файловия номер (`f`, `1`, `f2`) от началото.
fn trim_file_number(s: &str) -> &str {
    let mut end = 0;
    for (i, c) in s.char_indices() {
        if c.is_alphanumeric() || c == '_' {
            end = i + c.len_utf8();
        } else {
            break;
        }
    }
    &s[end..]
}

/// Има ли `,` между аргументите (извън низове и скоби)?
///
/// `f, "a", "b"` → `true` (има запетая между аргументите)
/// `f, "a"`      → `false` (има само разделителната след номера)
/// `f, "a,b"`    → `false` (запетаята е вътре в низ)
fn has_comma_between_args(after_hash: &str) -> bool {
    let s = after_hash.trim_start();
    // Пропускаме номера и първата запетая (разделител номер↔аргументи).
    let s = trim_file_number(s);
    let s = s.trim_start();
    let Some(s) = s.strip_prefix(',') else {
        return false;
    };
    let bytes = s.as_bytes();
    let mut in_str = false;
    let mut depth = 0i32;
    let mut i = 0;
    while i < bytes.len() {
        let c = bytes[i];
        if c == b'"' {
            in_str = !in_str;
        } else if !in_str {
            match c {
                b'(' | b'[' => depth += 1,
                b')' | b']' => depth -= 1,
                b',' if depth == 0 => return true,
                _ => {}
            }
        }
        i += 1;
    }
    false
}

// ---------------------------------------------------------------------------
// L3: `1 / 0` с ЛИТЕРАЛИ (compile-time в Excel)
// ---------------------------------------------------------------------------

fn lint_literal_division_by_zero(src: &str, out: &mut Vec<Issue>) {
    for (idx, line) in src.lines().enumerate() {
        let code = line.split('\'').next().unwrap_or("");
        if has_literal_div_zero(code) {
            out.push(Issue {
                code: "L3",
                severity: Severity::Error,
                line: idx + 1,
                message: "division by zero with LITERALS is a compile-time error in Excel \
                          (`On Error` не помага). Ползвай променлива: `d = 0: x = 1 / d`."
                    .to_string(),
            });
        }
    }
}

/// `... / 0`, `... \ 0` или `... Mod 0`, където 0 е ЛИТЕРАЛ.
///
/// ⚠️ **Същият клас паника като `find_len_numeric_literal`** (T212,
/// 2026-12-25): тук `bytes` са от `lower` (дължината ѝ може да е различна от
/// тази на входа), но `lower[i..]` се реже по **байтов** индекс. Сменено на
/// работа по знаци (`char_indices`), за да няма разлика между двете дължини.
fn has_literal_div_zero(code: &str) -> bool {
    let chars: Vec<char> = code.chars().collect();
    let at = |k: usize| -> Option<char> { chars.get(k).copied() };
    let mut in_str = false;
    let mut i = 0usize;
    while i < chars.len() {
        let c = chars[i];
        if c == '"' {
            in_str = !in_str;
            i += 1;
            continue;
        }
        if in_str {
            i += 1;
            continue;
        }
        if c == '/' || c == '\\' {
            let mut j = i + 1;
            while at(j) == Some(' ') {
                j += 1;
            }
            if at(j) == Some('0') {
                let exact_zero =
                    !matches!(at(j + 1), Some(a) if a.is_alphanumeric() || a == '.' || a == '_');
                if exact_zero {
                    let mut k = i;
                    while k > 0 && chars[k - 1] == ' ' {
                        k -= 1;
                    }
                    let has_lhs = k > 0
                        && (chars[k - 1].is_alphanumeric()
                            || chars[k - 1] == ')'
                            || chars[k - 1] == '"');
                    if has_lhs {
                        return true;
                    }
                }
            }
        }
        // `Mod 0` — само когато `Mod` е цяла дума и след него има литерал `0`.
        if c.eq_ignore_ascii_case(&'m')
            && at(i + 1).is_some_and(|x| x.eq_ignore_ascii_case(&'o'))
            && at(i + 2).is_some_and(|x| x.eq_ignore_ascii_case(&'d'))
            && (i == 0 || !(chars[i - 1].is_alphanumeric() || chars[i - 1] == '_'))
            && matches!(at(i + 3), Some(' ') | Some('\t'))
        {
            let mut k = i + 3;
            while matches!(at(k), Some(' ') | Some('\t')) {
                k += 1;
            }
            if at(k) == Some('0') {
                let exact = !matches!(at(k + 1), Some(a) if a.is_alphanumeric() || a == '.');
                if exact {
                    return true;
                }
            }
        }
        i += 1;
    }
    false
}

// ---------------------------------------------------------------------------
// L4: `Dim n As Integer` с литерал извън -32768..32767
// ---------------------------------------------------------------------------

fn lint_integer_overflow(module: &Module, out: &mut Vec<Issue>) {
    for proc in &module.procedures {
        if proc.name == crate::parser::MODULE_FIELD_MARKER {
            continue;
        }
        let mut int_names: Vec<String> = Vec::new();
        for d in module.decls.iter().chain(collect_decls(&proc.body).iter()) {
            if d.type_name
                .as_deref()
                .map(|t| t.eq_ignore_ascii_case("Integer"))
                .unwrap_or(false)
            {
                int_names.push(d.name.to_lowercase());
            }
        }
        if int_names.is_empty() {
            continue;
        }
        for stmt in &proc.body {
            if let Stmt::Assign { target, value, .. } = stmt {
                if !int_names.contains(&target.to_lowercase()) {
                    continue;
                }
                if let Expr::Int(n) = value {
                    if !(-32768..=32767).contains(n) {
                        out.push(Issue {
                            code: "L4",
                            severity: Severity::Error,
                            line: 0,
                            message: format!(
                                "`{} = {}` with `Dim {} As Integer` - does not fit in a \
                                 16-bit Integer. Excel says \"Constant expression not \
                                 representable\". Use `Long`.",
                                target, n, target
                            ),
                        });
                    }
                }
            }
        }
    }
}

// ---------------------------------------------------------------------------
// L6: `Resume` без `On Error`
// ---------------------------------------------------------------------------

fn lint_resume_without_error(module: &Module, out: &mut Vec<Issue>) {
    for proc in &module.procedures {
        if proc.name == crate::parser::MODULE_FIELD_MARKER {
            continue;
        }
        if body_has_on_error(&proc.body) {
            continue;
        }
        if body_has_resume(&proc.body) {
            out.push(Issue {
                code: "L6",
                severity: Severity::Error,
                line: 0,
                message: format!(
                    "`Resume` in `{}` without `On Error` - Excel says \"Resume without error\".",
                    proc.name
                ),
            });
        }
    }
}

fn body_any<F: Fn(&Stmt) -> bool + Copy>(body: &[Stmt], pred: F) -> bool {
    body.iter().any(|s| {
        if pred(s) {
            return true;
        }
        match s {
            Stmt::If {
                branches,
                else_body,
                ..
            } => {
                branches.iter().any(|(_, b)| body_any(b, pred))
                    || else_body
                        .as_deref()
                        .map(|b| body_any(b, pred))
                        .unwrap_or(false)
            }
            Stmt::For { body, .. }
            | Stmt::ForEach { body, .. }
            | Stmt::DoWhile { body, .. }
            | Stmt::While { body, .. }
            | Stmt::With { body, .. } => body_any(body, pred),
            Stmt::SelectCase { arms, .. } => arms.iter().any(|a| body_any(&a.body, pred)),
            _ => false,
        }
    })
}

fn body_has_resume(body: &[Stmt]) -> bool {
    body_any(body, |s| matches!(s, Stmt::Resume { .. }))
}

/// Обхожда **всички изрази** на тялото — на всяко ниво на вложеност и във
/// всяка част на statement-а (условие на `If`, граници на `For`, стойност на
/// присвояване, аргументи на `Debug.Print`, `Case` изрази, `With`-target).
///
/// Използва се от L13. **Защо не `walk_stmts`:** той вижда само
/// `Stmt::CallStmt`, а извикване-израз (`x = Two(1)`, `If Two(1) Then`,
/// `Debug.Print Two(1)`) е `Stmt::Assign`/`Stmt::If`/`Stmt::DebugPrint` с
/// `Expr::Call` вътре. Ранната версия на L13 проверяваше само `CallStmt` и
/// затова **не** хващаше `x = Two(1)`, макар коментарът ѝ да твърдеше обратното.
fn walk_exprs_in_body<F: FnMut(&Expr, Option<usize>)>(body: &[Stmt], f: &mut F) {
    for s in body {
        walk_exprs_in_stmt(s, f);
    }
}

fn walk_exprs_in_expr<F: FnMut(&Expr, Option<usize>)>(e: &Expr, f: &mut F) {
    walk_exprs_in_expr_at(e, None, f)
}

fn walk_exprs_in_expr_at<F: FnMut(&Expr, Option<usize>)>(
    e: &Expr,
    inherited: Option<usize>,
    f: &mut F,
) {
    f(e, inherited);
    match e {
        // ВАЖНО: `f(e)` ВИКАЩИЯТ е този, който вижда `Expr::Call` — значи
        // аргументите се обхождат, но не и пак самата `e` (иначе безкрайност).
        Expr::Call { args, .. } => {
            for a in args {
                walk_exprs_in_expr_at(a, inherited, f);
            }
        }
        Expr::Index { target, index } => {
            walk_exprs_in_expr_at(target, inherited, f);
            for a in index {
                walk_exprs_in_expr_at(a, inherited, f);
            }
        }
        Expr::MemberCall { target, args, .. } => {
            walk_exprs_in_expr_at(target, inherited, f);
            for a in args {
                walk_exprs_in_expr_at(a, inherited, f);
            }
        }
        Expr::Member { target, .. } => walk_exprs_in_expr_at(target, inherited, f),
        Expr::Binary { left, right, .. } => {
            walk_exprs_in_expr_at(left, inherited, f);
            walk_exprs_in_expr_at(right, inherited, f);
        }
        Expr::Unary { operand, .. } => walk_exprs_in_expr_at(operand, inherited, f),
        Expr::Paren(inner) => walk_exprs_in_expr_at(inner, inherited, f),
        Expr::Named { value, .. } => walk_exprs_in_expr_at(value, inherited, f),
        Expr::Int(_)
        | Expr::Float(_)
        | Expr::Str(_)
        | Expr::DateLit(_)
        | Expr::Bool(_)
        | Expr::Empty
        | Expr::ExplicitEmpty
        | Expr::Null
        | Expr::Nothing
        | Expr::Me
        | Expr::Var(_)
        | Expr::NewObject { .. } => {}
    }
}

fn walk_exprs_in_clause<F: FnMut(&Expr, Option<usize>)>(
    c: &crate::ast::CaseClause,
    inherited: Option<usize>,
    f: &mut F,
) {
    use crate::ast::CaseClause;
    match c {
        CaseClause::Values(list) => {
            for e in list {
                walk_exprs_in_expr_at(e, inherited, f);
            }
        }
        CaseClause::Range(a, b) => {
            walk_exprs_in_expr_at(a, inherited, f);
            walk_exprs_in_expr_at(b, inherited, f);
        }
        CaseClause::Is(_, e) => walk_exprs_in_expr_at(e, inherited, f),
        CaseClause::AnyOf(items) => {
            for it in items {
                walk_exprs_in_clause(it, inherited, f);
            }
        }
        CaseClause::Else => {}
    }
}

/// Изразите на един statement (вложените блокове се обхождат рекурсивно).
///
/// `f` получава израза и **реда**, който да се използва, ако самият израз
/// няма ред в AST-а: за statement-извикване това е редът на statement-а, за
/// изразите в `If` — редът на `If`. `None` = редът е неизвестен.
fn walk_exprs_in_stmt<F: FnMut(&Expr, Option<usize>)>(s: &Stmt, f: &mut F) {
    match s {
        // Стойността наследява реда на statement-а (`x = Two(1)`).
        Stmt::Assign { value, line, .. } => {
            let at = if *line > 0 { Some(*line) } else { None };
            walk_exprs_in_expr_at(value, at, f);
        }
        Stmt::Let { value, .. }
        | Stmt::Set { value, .. }
        | Stmt::MemberAssign { value, .. }
        | Stmt::IndexAssign { value, .. }
        | Stmt::SetIndexAssign { value, .. }
        | Stmt::IndexTargetAssign { value, .. }
        | Stmt::WithAssign { value, .. }
        | Stmt::WithMemberAssign { value, .. }
        | Stmt::PutFile { value, .. } => walk_exprs_in_expr(value, f),
        Stmt::DebugAssert { cond } => walk_exprs_in_expr(cond, f),
        Stmt::ReDim { bounds, .. } => {
            for (a, b) in bounds {
                walk_exprs_in_expr(a, f);
                walk_exprs_in_expr(b, f);
            }
        }
        Stmt::CallStmt { name, args, line } => {
            // Statement-извикването САМО СЕБЕ СИ е извикване: подаваме го като
            // `Expr::Call`, за да го види проверката (иначе се обхождат само
            // аргументите — точно това чупеше L13). Редът е на statement-а.
            walk_exprs_in_expr_at(
                &Expr::Call {
                    name: name.clone(),
                    args: args.clone(),
                },
                Some(*line),
                f,
            );
        }
        Stmt::WithCall { args, .. } => {
            // `With`-relative (`.Add x`) — член на обекта от `With`, не
            // процедура от този модул. Само аргументите.
            for a in args {
                walk_exprs_in_expr(a, f);
            }
        }
        Stmt::ExprStmt { expr } => walk_exprs_in_expr(expr, f),
        Stmt::DebugPrint { parts, .. } => {
            for p in parts {
                walk_exprs_in_expr(p, f);
            }
        }
        Stmt::If {
            branches,
            else_body,
            line,
        } => {
            // Условията наследяват реда на `If` — това е „къде да се гледа" за
            // извикване-израз (`If Two(1) Then`).
            let at = if *line > 0 { Some(*line) } else { None };
            for (c, b) in branches {
                walk_exprs_in_expr_at(c, at, f);
                walk_exprs_in_body(b, f);
            }
            if let Some(b) = else_body.as_deref() {
                walk_exprs_in_body(b, f);
            }
        }
        Stmt::For {
            start,
            end,
            step,
            body,
            ..
        } => {
            walk_exprs_in_expr(start, f);
            walk_exprs_in_expr(end, f);
            if let Some(st) = step {
                walk_exprs_in_expr(st, f);
            }
            walk_exprs_in_body(body, f);
        }
        Stmt::ForEach { iterable, body, .. } => {
            walk_exprs_in_expr(iterable, f);
            walk_exprs_in_body(body, f);
        }
        Stmt::DoWhile { cond, body, .. } | Stmt::While { cond, body } => {
            walk_exprs_in_expr(cond, f);
            walk_exprs_in_body(body, f);
        }
        Stmt::With { target, body } => {
            walk_exprs_in_expr(target, f);
            walk_exprs_in_body(body, f);
        }
        Stmt::SelectCase { subject, arms } => {
            walk_exprs_in_expr(subject, f);
            for arm in arms {
                walk_exprs_in_clause(&arm.clause, None, f);
                walk_exprs_in_body(&arm.body, f);
            }
        }
        Stmt::Dim { decls } => {
            for d in decls {
                if let Some(init) = &d.init {
                    walk_exprs_in_expr(init, f);
                }
                if let Some(bounds) = &d.bounds {
                    for (a, b) in bounds {
                        walk_exprs_in_expr(a, f);
                        walk_exprs_in_expr(b, f);
                    }
                }
            }
        }
        Stmt::Open { path, file_num, .. } => {
            walk_exprs_in_expr(path, f);
            walk_exprs_in_expr(file_num, f);
        }
        Stmt::CloseFiles { file_num } => {
            if let Some(e) = file_num {
                walk_exprs_in_expr(e, f);
            }
        }
        Stmt::PrintFile {
            file_num, parts, ..
        } => {
            walk_exprs_in_expr(file_num, f);
            for p in parts {
                walk_exprs_in_expr(p, f);
            }
        }
        Stmt::WriteFile { file_num, parts } => {
            walk_exprs_in_expr(file_num, f);
            for p in parts {
                walk_exprs_in_expr(p, f);
            }
        }
        Stmt::LineInputFile { file_num, .. } => walk_exprs_in_expr(file_num, f),
        Stmt::InputFile { file_num, .. } => walk_exprs_in_expr(file_num, f),
        Stmt::SeekFile { file_num, pos } => {
            walk_exprs_in_expr(file_num, f);
            walk_exprs_in_expr(pos, f);
        }
        Stmt::GetFile { file_num, pos, .. } => {
            walk_exprs_in_expr(file_num, f);
            if let Some(p) = pos {
                walk_exprs_in_expr(p, f);
            }
        }
        Stmt::Erase { .. }
        | Stmt::WithExprStmt { .. }
        | Stmt::Exit { .. }
        | Stmt::Nop
        | Stmt::Label { .. }
        | Stmt::GoTo { .. }
        | Stmt::OnError { .. }
        | Stmt::Resume { .. } => {}
    }
}

fn body_has_on_error(body: &[Stmt]) -> bool {
    body_any(body, |s| matches!(s, Stmt::OnError { .. }))
}

/// Събира **всички** `Dim` декларации в тялото, включително във вложени блокове.
///
/// **Защо рекурсия:** реален код декларира вътре в цикли:
/// ```vb
/// For x = 1 To lrow
///     Dim colVal1_Sheet As String: colVal1_Sheet = ...
/// Next
/// ```
/// Без рекурсия L2 даваше фалшиво „недекларирана променлива" за
/// `colVal1_Sheet` (реален модул `modFunctions.bas`).
fn collect_decls(body: &[Stmt]) -> Vec<crate::ast::Decl> {
    let mut out = Vec::new();
    collect_decls_into(body, &mut out);
    out
}

fn collect_decls_into(body: &[Stmt], out: &mut Vec<crate::ast::Decl>) {
    for s in body {
        match s {
            Stmt::Dim { decls } => out.extend(decls.iter().cloned()),
            Stmt::If {
                branches,
                else_body,
                ..
            } => {
                for (_, b) in branches {
                    collect_decls_into(b, out);
                }
                if let Some(b) = else_body {
                    collect_decls_into(b, out);
                }
            }
            Stmt::For { body, .. }
            | Stmt::ForEach { body, .. }
            | Stmt::DoWhile { body, .. }
            | Stmt::While { body, .. }
            | Stmt::With { body, .. } => collect_decls_into(body, out),
            Stmt::SelectCase { arms, .. } => {
                for a in arms {
                    collect_decls_into(&a.body, out);
                }
            }
            _ => {}
        }
    }
}

// ---------------------------------------------------------------------------
// L2: Недекларирана променлива при `Option Explicit`
// ---------------------------------------------------------------------------

/// Обекти, които VBA/Excel дефинират имплицитно — никога не се декларират.
///
/// Извлечени от **реален код** (`scripts/_lint_real.txt`), не от документация:
/// това са имената, които старата версия на L2 погрешно отчиташе.
const VBA_IMPLICIT_OBJECTS: &[&str] = &[
    // --- VBA ядро ---
    "err",
    "application",
    "debug",
    "vbcrlf",
    "me",
    "nothing",
    "empty",
    "null",
    // --- Excel обектен модел ---
    "thisworkbook",
    "activeworkbook",
    "activesheet",
    "activecell",
    "activedocument",
    "selection",
    "worksheets",
    "workbooks",
    "sheets",
    "cells",
    "range",
    "rows",
    "columns",
    "ranges",
    // --- Excel глобални обекти ---
    "excel",
    "word",
    "outlook",
    "wscript",
    // --- ADO/DAO (реален код ги ползва без Dim) ---
    "currentdb",
    "currentproject",
    // --- Събитийни параметри (Excel ги подава) ---
    "cancel",
    "target",
    "inputstr",
    "sh",
    "shp",
    // --- Application членове, достъпни без префикс (VB6/VBA) ---
    // `DecimalSeparator` и `ThousandsSeparator` са Application свойства, но
    // VBA ги позволява и без `Application.` (кратък синтаксис).
    "decimalseparator",
    "thousandsseparator",
    "localeid",
    // --- Обекти, инстанцирани в ДРУГ модул на проекта ---
    // `Workload` е име на клас, инстанциран като глобален `Dim` в друг модул.
    // Консервативно: не го броим за грешка (иначе L2 дава фалшиви).
    "workload",
    "workloadinweek",
];

/// Дали името прилича на **контрола** от UserForm (`tbName`, `cbPriority`).
///
/// В `.frm` файл контролите са имплицитни полета — не се декларират с `Dim`,
/// а идват от дефиницията на формата. Разпознаваме ги по стандартните
/// префикси, които VBA редакторът сам слага.
fn looks_like_form_control(lower: &str) -> bool {
    const PREFIXES: &[&str] = &[
        "tb", "txt", "cb", "cmb", "lst", "opt", "chk", "cmd", "btn", "lb", "lbl", "frm", "fra",
        "img", "spi", "scb", "tgl", "mpg", "tab", "pag", "ref", "lab",
    ];
    PREFIXES
        .iter()
        .any(|p| lower.len() > p.len() && lower.starts_with(p))
}

/// Excel: `Variable not defined` (compile-time при `Option Explicit`).
///
/// ВАЖНО: консервативно — събираме само чисти `Var` четения (не членове след
/// `.`, не имена на извиквани функции). Затова няма фалшиви положителни при
/// `obj.Field` и `Foo()`.
///
/// ВАЖНО (научено от реалния код, 38 модула): VBA има **имплицитни** имена,
/// които никога не се декларират. Ако ги третираме като „недекларирани", L2
/// става неизползваем (дава 200+ фалшиви). Затова ги добавяме като „познати":
///
/// * **обекти на Excel/VBA** (`Err`, `Application`, `ThisWorkbook`, `ActiveSheet`…),
/// * **имена на други процедури в СЪЩИЯ модул** — рекурсия и взаимни извиквания
///   (`lstMeasId` вика `lstMeasId`, `Measurement` вика `Measurement`),
/// * **членове на Enum** (`xlUp`, `vbTextCompare` — в `builtins::CONSTANTS`),
/// * **контроли на UserForm** (`tbUsrName`, `cbPriority`) — те са полета на
///   `.frm` и се разпознават по префикс (`tb`, `cb`, `lst`, `opt`, `chk`,
///   `cmd`, `btn`, `lbl`, `txt`, `frm`).
fn lint_undeclared_variables(module: &Module, out: &mut Vec<Issue>) {
    let mut globals: Vec<String> = module.decls.iter().map(|d| d.name.to_lowercase()).collect();
    for (n, _) in &module.consts {
        globals.push(n.to_lowercase());
    }
    for u in &module.udts {
        globals.push(u.name.to_lowercase());
    }
    // Enum членове и `Const` — вече са в `module.consts` (виж цикъла по-горе).
    // Имената на ВСИЧКИ процедури в модула — рекурсията и взаимните
    // извиквания не са „недекларирани променливи".
    for p in &module.procedures {
        globals.push(p.name.to_lowercase());
    }
    // Имплицитни обекти на Excel/VBA — никога не се декларират.
    for n in VBA_IMPLICIT_OBJECTS {
        globals.push((*n).to_string());
    }
    let known_builtin =
        |n: &str| crate::builtins::is_builtin(n) || crate::builtins::lookup_constant(n).is_some();

    for proc in &module.procedures {
        if proc.name == crate::parser::MODULE_FIELD_MARKER {
            continue;
        }
        let mut locals: Vec<String> = proc.params.iter().map(|p| p.to_lowercase()).collect();
        for d in module.decls.iter().chain(collect_decls(&proc.body).iter()) {
            locals.push(d.name.to_lowercase());
        }
        collect_for_vars(&proc.body, &mut locals);
        if proc.kind.returns_value() {
            locals.push(proc.name.to_lowercase());
        }
        locals.push("me".to_string());

        let mut reads: Vec<String> = Vec::new();
        for stmt in &proc.body {
            collect_reads(stmt, &mut reads);
        }
        let mut reported: Vec<String> = Vec::new();
        for name in reads {
            let lower = name.to_lowercase();
            if lower.is_empty()
                || locals.contains(&lower)
                || globals.contains(&lower)
                || known_builtin(&lower)
                || looks_like_form_control(&lower)
                || reported.contains(&lower)
            {
                continue;
            }
            reported.push(lower);
            out.push(Issue {
                code: "L2",
                severity: Severity::Error,
                line: 0,
                message: format!(
                    "undeclared variable `{}` in `{}` (module has `Option Explicit`) - \
                     Excel says \"Variable not defined\". Add `Dim {} As ...`.",
                    name, proc.name, name
                ),
            });
        }
    }
}

fn collect_for_vars(body: &[Stmt], out: &mut Vec<String>) {
    for s in body {
        match s {
            Stmt::For { var, body, .. } | Stmt::ForEach { var, body, .. } => {
                out.push(var.to_lowercase());
                collect_for_vars(body, out);
            }
            Stmt::If {
                branches,
                else_body,
                ..
            } => {
                for (_, b) in branches {
                    collect_for_vars(b, out);
                }
                if let Some(b) = else_body {
                    collect_for_vars(b, out);
                }
            }
            Stmt::DoWhile { body, .. } | Stmt::While { body, .. } | Stmt::With { body, .. } => {
                collect_for_vars(body, out)
            }
            Stmt::SelectCase { arms, .. } => {
                for a in arms {
                    collect_for_vars(&a.body, out);
                }
            }
            _ => {}
        }
    }
}

/// Събира имената, които се **четат** (не target на `=`, не член след `.`).
fn collect_reads(stmt: &Stmt, out: &mut Vec<String>) {
    match stmt {
        Stmt::Assign {
            target,
            value,
            line: _,
        } => {
            // `x = 5` — `target` е име, което се ЧЕТЕ заедно с присвояването
            // (VBA го брои като употреба; при `Option Explicit` трябва да е
            // декларирано). `Let`/`Set` са изрични и също изискват декларация.
            out.push(target.clone());
            expr_reads(value, out);
        }
        Stmt::Let { target, value } | Stmt::Set { target, value } => {
            out.push(target.clone());
            expr_reads(value, out);
        }
        Stmt::IndexAssign { index, value, .. } => {
            for e in index {
                expr_reads(e, out);
            }
            expr_reads(value, out);
        }
        Stmt::ReDim { bounds, .. } => {
            for (a, b) in bounds {
                expr_reads(a, out);
                expr_reads(b, out);
            }
        }
        Stmt::MemberAssign { value, .. }
        | Stmt::WithAssign { value, .. }
        | Stmt::WithMemberAssign { value, .. } => expr_reads(value, out),
        Stmt::CallStmt { args, .. } | Stmt::WithCall { args, .. } => {
            for a in args {
                expr_reads(a, out);
            }
        }
        Stmt::DebugPrint { parts, .. } => {
            for p in parts {
                expr_reads(p, out);
            }
        }
        Stmt::DebugAssert { cond } => expr_reads(cond, out),
        Stmt::If {
            branches,
            else_body,
            ..
        } => {
            for (c, b) in branches {
                expr_reads(c, out);
                for s in b {
                    collect_reads(s, out);
                }
            }
            if let Some(b) = else_body {
                for s in b {
                    collect_reads(s, out);
                }
            }
        }
        Stmt::For {
            start,
            end,
            step,
            body,
            ..
        } => {
            expr_reads(start, out);
            expr_reads(end, out);
            if let Some(s) = step {
                expr_reads(s, out);
            }
            for s in body {
                collect_reads(s, out);
            }
        }
        Stmt::ForEach { iterable, body, .. } => {
            expr_reads(iterable, out);
            for s in body {
                collect_reads(s, out);
            }
        }
        Stmt::DoWhile { cond, body, .. } => {
            expr_reads(cond, out);
            for s in body {
                collect_reads(s, out);
            }
        }
        Stmt::While { cond, body } => {
            expr_reads(cond, out);
            for s in body {
                collect_reads(s, out);
            }
        }
        Stmt::With { target, body } => {
            expr_reads(target, out);
            for s in body {
                collect_reads(s, out);
            }
        }
        Stmt::SelectCase { subject, arms } => {
            expr_reads(subject, out);
            for a in arms {
                for s in &a.body {
                    collect_reads(s, out);
                }
            }
        }
        Stmt::Dim { decls } => {
            for d in decls {
                if let Some(init) = &d.init {
                    expr_reads(init, out);
                }
                if let Some(bounds) = &d.bounds {
                    for (a, b) in bounds {
                        expr_reads(a, out);
                        expr_reads(b, out);
                    }
                }
            }
        }
        _ => {}
    }
}

/// Имена, които се **четат** в израз.
///
/// ВАЖНО: `Expr::Call { name, .. }` НЕ добавя `name` — това е име на функция,
/// а не променлива. Така няма фалшиви положителни за `Foo()`.
fn expr_reads(e: &Expr, out: &mut Vec<String>) {
    match e {
        Expr::Var(name) => {
            if !name.starts_with('.') {
                out.push(name.clone());
            }
        }
        Expr::Call { args, .. } => {
            for a in args {
                expr_reads(a, out);
            }
        }
        Expr::Member { target, .. } => expr_reads(target, out),
        Expr::MemberCall { target, args, .. } => {
            expr_reads(target, out);
            for a in args {
                expr_reads(a, out);
            }
        }
        Expr::Index { target, index } => {
            expr_reads(target, out);
            for i in index {
                expr_reads(i, out);
            }
        }
        Expr::Binary { left, right, .. } => {
            expr_reads(left, out);
            expr_reads(right, out);
        }
        Expr::Unary { operand, .. } => expr_reads(operand, out),
        Expr::Paren(inner) => expr_reads(inner, out),
        // `Name:=value` — вътрешният израз се чете като всеки друг.
        Expr::Named { value, .. } => expr_reads(value, out),
        _ => {}
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn check(src: &str) -> Vec<Issue> {
        let m = crate::parser::parse(src).expect("must parse");
        lint(&m, src)
    }

    fn codes(issues: &[Issue]) -> Vec<&'static str> {
        issues.iter().map(|i| i.code).collect()
    }

    /// Изпълнява `src` и връща редовете от `Debug.Print` (както
    /// `tests/doc_bugs.rs`). Ползва се за поведението на аргументите, което
    /// е свързано с L13 (празна позиция, `name:=`).
    fn run(src: &str) -> Vec<String> {
        let mut i = crate::interp::Interp::new();
        i.load(src).expect("load");
        i.call("Main", &[]).expect("call");
        let lines = i.output.borrow().lines.clone();
        lines
    }

    // --- L1: Type/Enum след процедура ---------------------------------------

    #[test]
    fn l1_enum_after_procedure_is_error() {
        let src = "\
Sub First()
End Sub

Enum Color
    Red
End Enum
";
        let issues = check(src);
        assert!(codes(&issues).contains(&"L1"), "expected L1: {:?}", issues);
    }

    #[test]
    fn l1_enum_before_procedure_is_ok() {
        // `Private Enum` — и за L1, и за L8 е чисто.
        let src = "\
Private Enum Color
    Red
End Enum

Sub First()
End Sub
";
        assert!(codes(&check(src)).is_empty());
    }

    // --- L1 / R18: module-level декларация след процедура ---------------------

    #[test]
    fn r18_public_const_after_procedure_is_error() {
        // Измерено в реален Excel 16.0 (2026-12-24): този модул НЕ се
        // компилира — `Only comments may appear after End Sub`.
        let src = "\
Sub Main()
    Debug.Print \"ran\"
End Sub

Public Const LATE_CONST As Long = 27
";
        let issues = check(src);
        assert!(codes(&issues).contains(&"L1"), "expected L1: {:?}", issues);
    }

    #[test]
    fn r18_private_dim_after_procedure_is_error() {
        let src = "\
Sub Main()
End Sub

Private mCount As Long
";
        let issues = check(src);
        assert!(codes(&issues).contains(&"L1"), "expected L1: {:?}", issues);
    }

    #[test]
    fn r18_const_before_procedure_is_ok() {
        let src = "\
Public Const EARLY_CONST As Long = 27

Sub Main()
    Debug.Print EARLY_CONST
End Sub
";
        let issues = check(src);
        assert!(codes(&issues).is_empty(), "unexpected: {:?}", issues);
    }

    #[test]
    fn r18_module_fields_with_no_procedures_are_ok() {
        // Реален случай: модул, който започва с `Public Const`, после има
        // `Private` полета и процедури СЛЕД тях.
        //
        // Първата версия на проверката слагаше `first_proc_line` още при
        // `Private m_rates` → всяко следващо поле ставаше „след процедура"
        // и целият модул светваше с фалшив L1.
        let src = "\
Attribute VB_Name = \"modSample\"
Option Explicit

Public Const FX_PER_UNIT As Double = 1.95583

Private m_rates As Variant
Private m_cacheDate As Double
Private m_cacheLabel As String

Public Function Fx_PerUnit() As Double
    Fx_PerUnit = FX_PER_UNIT
End Function
";
        let issues = check(src);
        assert!(codes(&issues).is_empty(), "false L1: {:?}", issues);
    }

    // --- L13 / R19: извикване с по-малко аргументи ---------------------------

    #[test]
    fn r19_call_with_too_few_arguments_is_error() {
        // Измерено в реален Excel 16.0: `Two 1` при `Sub Two(a, b)` →
        // COMPILE ERROR `Argument not optional`.
        let src = "\
Sub Main()
    Two 1
End Sub

Private Sub Two(ByVal a As Long, ByVal b As Long)
End Sub
";
        let issues = check(src);
        assert!(
            codes(&issues).contains(&"L13"),
            "expected L13: {:?}",
            issues
        );
    }

    #[test]
    fn r19_call_reports_the_line_of_the_call() {
        // AST-ът пази реда на `CallStmt` (ново поле `line`), за да може
        // съобщението да води до реда, не само до името на процедурата.
        let src = "\
Sub Main()
    Debug.Print \"one\"
    Debug.Print \"two\"
    Two 1
End Sub

Private Sub Two(ByVal a As Long, ByVal b As Long)
End Sub
";
        let issue = check(src)
            .into_iter()
            .find(|i| i.code == "L13")
            .expect("L13");
        assert_eq!(issue.line, 4, "the call is on line 4");
    }

    #[test]
    fn r19_optional_parameter_is_not_required() {
        // `Optional` (със или без default) не се брои за задължителен.
        let src = "\
Sub Main()
    Greet \"Ada\"
End Sub

Private Sub Greet(ByVal name As String, Optional ByVal greeting As String = \"Hello\")
End Sub
";
        let issues = check(src);
        assert!(
            !codes(&issues).contains(&"L13"),
            "Optional must not be required: {:?}",
            issues
        );
    }

    #[test]
    fn r19_optional_without_default_is_not_required() {
        // `Optional x` без `= default` — задължителен не е.
        let src = "\
Sub Main()
    Greet \"Ada\"
End Sub

Private Sub Greet(ByVal name As String, Optional ByVal greeting As String)
End Sub
";
        let issues = check(src);
        assert!(
            !codes(&issues).contains(&"L13"),
            "Optional without a default: {:?}",
            issues
        );
    }

    #[test]
    fn r19_param_array_is_not_required() {
        // `ParamArray` е по избор — `Sum` без аргументи е валидно.
        let src = "\
Sub Main()
    Sum
End Sub

Private Sub Sum(ParamArray nums() As Variant)
End Sub
";
        let issues = check(src);
        assert!(
            !codes(&issues).contains(&"L13"),
            "ParamArray must not be required: {:?}",
            issues
        );
    }

    #[test]
    fn r19_full_argument_call_is_ok() {
        let src = "\
Sub Main()
    Two 1, 2
End Sub

Private Sub Two(ByVal a As Long, ByVal b As Long)
End Sub
";
        let issues = check(src);
        assert!(codes(&issues).is_empty(), "unexpected: {:?}", issues);
    }

    // --- Arguments: blank positions and `name:=` (parser + interpreter) -----

    /// Пазител за самия обхождащ код: `walk_exprs_in_body` трябва да подава
    /// **и** statement-извикването, **и** извикванията-изрази, включително във
    /// вложени блокове. Точно тук L13 се чупеше тихо: `CallStmt` се виждаше
    /// само през аргументите си, а `If`-условие не се обхождаше.
    #[test]
    fn r19_walker_sees_statement_and_expression_calls() {
        let src = "\
Sub Main()
    Two 1
    If Three(1) > 0 Then
        x = Three(2)
    End If
End Sub
";
        let m = crate::parser::parse(src).expect("parse");
        let mut seen: Vec<(String, Option<usize>)> = Vec::new();
        for p in &m.procedures {
            walk_exprs_in_body(&p.body, &mut |e, line| {
                if let Expr::Call { name, .. } = e {
                    seen.push((name.clone(), line));
                }
            });
        }
        assert_eq!(
            seen,
            vec![
                ("Two".to_string(), Some(2)),
                ("Three".to_string(), Some(3)),
                ("Three".to_string(), Some(4)),
            ],
            "a statement call and a value assignment carry their own line; \
             the `If` condition carries the `If` line"
        );
    }

    #[test]
    fn r19_blank_position_does_not_shift_later_arguments() {
        // Преди: `Blank 1, , 3` стигаше като 2 аргумента, значи `3` ставаше
        // `b`, а `c` получаваше `Empty` — тихо грешен резултат.
        let out = run("\
Sub Main()
    Blank 1, , 3
End Sub
Private Sub Blank(ByVal a As Long, ByVal b As Long, ByVal c As Long)
    Debug.Print a & \"/\" & (b = Empty) & \"/\" & c
End Sub
");
        assert_eq!(out, vec!["1/True/3"]);
    }

    #[test]
    fn r19_named_argument_binds_its_parameter() {
        // Преди парсерът изхвърляше `b:=` и `2` ставаше първи аргумент.
        let out = run("\
Sub Main()
    Named 1, b:=2
End Sub
Private Sub Named(ByVal a As Long, ByVal b As Long)
    Debug.Print a & \"/\" & b
End Sub
");
        assert_eq!(out, vec!["1/2"]);
    }

    /// **T212 R22** (измерено 2026-12-24): `Two(Empty, 0)` е **валидно** в Excel
    /// — `Empty` е подадена стойност, не липсващ аргумент. Преди това `--lint`
    /// даваше L13 и `test.sh` в T212 спираше на работещ код.
    #[test]
    fn r22_explicit_empty_is_a_passed_argument() {
        let src = "\
Option Explicit
Private Sub Two(ByVal a As Variant, ByVal b As Long)
    Debug.Print \"two\"
End Sub
Sub Main()
    Two 0, 0
    Two Nothing, 0
    Two Empty, 0
    Two Empty, Empty
End Sub
";
        let issues = check(src);
        assert!(
            !codes(&issues).contains(&"L13"),
            "`Empty` is a passed argument, not a gap: {:?}",
            issues
        );
    }

    /// Обратната страна на R22: **истинската** празна позиция и липсващият
    /// аргумент трябва да продължат да се хващат.
    #[test]
    fn r22_real_gaps_are_still_reported() {
        let src = "\
Option Explicit
Private Sub Two(ByVal a As Variant, ByVal b As Long)
    Debug.Print \"two\"
End Sub
Sub Main()
    Two , 0
    Two 1
    Two 1,
    Two b:=0
End Sub
";
        let lines: Vec<usize> = check(src)
            .into_iter()
            .filter(|i| i.code == "L13")
            .map(|i| i.line)
            .collect();
        // Редовете: 1 Option, 2 Private Sub, 3 body, 4 End Sub, 5 Sub Main,
        // 6 `Two , 0` · 7 `Two 1` · 8 `Two 1,` · 9 `Two b:=0`
        assert_eq!(lines, vec![6, 7, 8, 9], "all four gaps: {:?}", lines);
    }

    /// `Empty` стига до параметъра като стойност (`IsNull` = False, `TypeName`).
    #[test]
    fn r22_explicit_empty_reaches_the_parameter() {
        let out = run("\
Sub Main()
    Show Empty, 7
    Show 0, 7
End Sub
Private Sub Show(ByVal a As Variant, ByVal b As Long)
    Debug.Print TypeName(a) & \"/\" & IsNull(a) & \"/\" & b
End Sub
");
        // `Empty` остава `Empty`; `0` е `Long` (целочислен литерал, като Excel).
        assert_eq!(out, vec!["Empty/False/7", "Long/False/7"]);
    }

    /// **R22 (втора част), T212 2026-12-24:** `Empty` в **израз**
    /// (`x = Two(Empty, 0)`) също е подаден аргумент.
    ///
    /// 1.0.6 поправи само statement пътя (`Two Empty, 0`) — `expr_after_name`
    /// още викаше `parse_expr`, значи изразите падаха с фалшив L13.
    #[test]
    fn r22_explicit_empty_in_an_expression_is_not_missing() {
        let src = "\
Option Explicit
Public Function Two(ByVal a As Variant, ByVal b As Long) As Long
    Two = b
End Function
Public Function Caller() As Long
    Caller = Two(Empty, 0)
End Function
";
        let issues = check(src);
        assert!(
            !codes(&issues).contains(&"L13"),
            "`Empty` in an expression is a passed argument: {:?}",
            issues
        );
    }

    /// **R23 (T212, 2026-12-24):** L13 вижда и процедури от **други** модули.
    ///
    /// Преди `Victim(1)` при `Victim` в `modA.bas` минаваше без нито един ред —
    /// а Excel дава *Argument not optional*. Същият клас като B16.
    #[test]
    fn r23_cross_module_missing_argument_is_reported() {
        let a = crate::parser::parse(
            "Attribute VB_Name = \"modA\"\nOption Explicit\n\
             Public Function Victim(ByVal a As Variant, ByVal b As Long) As Long\n\
                 Victim = b\nEnd Function\n",
        )
        .expect("parse modA");
        let b = crate::parser::parse(
            "Attribute VB_Name = \"modB\"\nOption Explicit\n\
             Public Function Caller2() As Long\n\
                 Caller2 = Victim(1)\nEnd Function\n",
        )
        .expect("parse modB");

        // Само modB, но с процедурите на modA → L13.
        let out = lint_in_project(&b, "", &a.procedures);
        assert!(
            codes(&out).contains(&"L13"),
            "cross-module call must be checked: {:?}",
            out
        );
        assert!(
            out.iter().any(|i| i.message.contains("another module")),
            "the message must say where the definition lives: {:?}",
            out
        );

        // Без тях (както е днес `--lint` на един файл) — мълчи, защото не знае.
        assert!(!codes(&lint(&b, "")).contains(&"L13"));
    }

    /// Обратната страна на R23: `Victim(Empty, 0)` от друг модул **не** гърми.
    #[test]
    fn r23_cross_module_explicit_empty_is_not_reported() {
        let a = crate::parser::parse(
            "Attribute VB_Name = \"modA\"\nOption Explicit\n\
             Public Function Victim(ByVal a As Variant, ByVal b As Long) As Long\n\
                 Victim = b\nEnd Function\n",
        )
        .expect("parse modA");
        let b = crate::parser::parse(
            "Attribute VB_Name = \"modB\"\nOption Explicit\n\
             Public Function Caller() As Long\n\
                 Caller = Victim(Empty, 0)\nEnd Function\n",
        )
        .expect("parse modB");
        let out = lint_in_project(&b, "", &a.procedures);
        assert!(!codes(&out).contains(&"L13"), "{:?}", out);
    }

    // --- Panic hардъри: вход, на който линтерът падаше (T212, 2026-12-25) ----

    /// **Паника 1/2: UTF-8 BOM.** `Set-Content -Encoding utf8` в PowerShell 5.1
    /// го добавя. `find_len_numeric_literal` смесваше байтове от `code` с
    /// индекси в `to_lowercase()` → `lower[i..]` не е граница на символ →
    /// `panicked at lint.rs`. Тестът вика `--lint` и изисква да НЕ падне.
    #[test]
    fn bug_bom_file_does_not_panic_the_linter() {
        let src = "\u{feff}Option Explicit\nSub A()\nEnd Sub\n";
        // Не бива да паникне; резултатът (грешка) е отделен въпрос.
        let out = lint_source(src);
        assert!(
            out.iter().all(|i| i.code != "BOM"),
            "lint_source не вижда BOM"
        );
    }

    /// **Паника 2/2: кирилски идентификатор и `İ`.** `İ` се сваля до 2 знака
    /// (`i` + combining dot), значи дължината на `to_lowercase()` е различна
    /// от тази на входа — старият код падаше на всеки такъв ред.
    #[test]
    fn bug_non_ascii_input_does_not_panic_the_linter() {
        for src in [
            "Option Explicit\nSub A()\n    Dim дата As String\nEnd Sub\n",
            "Option Explicit\nSub A()\n    Debug.Print \"İstanbul\"\nEnd Sub\n",
            "Option Explicit\nSub A()\n    Debug.Print \"тест\" ' коментар\nEnd Sub\n",
            "\u{feff}Option Explicit\nSub A()\n    Debug.Print \"İstanbul тест\"\nEnd Sub\n",
        ] {
            let _ = lint_source(src); // паника = провален тест
            let _ = crate::parser::parse(src).map(|m| lint(&m, src));
        }
    }

    /// `Len()`/`Mod 0` разпознаването работи и след смяната на байтове → знаци.
    #[test]
    fn bug_l11_and_l3_still_fire_on_ascii() {
        let l11 = lint_source("Sub A()\n    Debug.Print Len(42)\nEnd Sub\n");
        assert!(codes(&l11).contains(&"L11"), "{:?}", l11);
        let l11_cyr = lint_source(
            "Sub A()\n    Debug.Print \"кирилица\"\n    Debug.Print Len(42)\nEnd Sub\n",
        );
        assert!(codes(&l11_cyr).contains(&"L11"), "{:?}", l11_cyr);

        let l3 = lint_source("Sub A()\n    Debug.Print 1 Mod 0\nEnd Sub\n");
        assert!(codes(&l3).contains(&"L3"), "{:?}", l3);
        let l3b = lint_source("Sub A()\n    Debug.Print 1 / 0\nEnd Sub\n");
        assert!(codes(&l3b).contains(&"L3"), "{:?}", l3b);
        // Без литерал 0 не бива да гърми.
        let ok = lint_source("Sub A()\n    Dim d As Double\n    Debug.Print 1 / d\n    Debug.Print 5 Mod 2\nEnd Sub\n");
        assert!(!codes(&ok).contains(&"L3"), "{:?}", ok);
    }

    #[test]
    fn r19_call_inside_if_condition_is_checked() {
        // Извикване-израз (`x = Two(1)`, `If Two(1) Then`) е най-честият вид.
        // Ранната версия обхождаше само `CallStmt` и го пропускаше.
        let src = "\
Sub Main()
    If Two(1) > 0 Then
        Debug.Print \"x\"
    End If
End Sub

Private Function Two(ByVal a As Long, ByVal b As Long) As Long
    Two = a + b
End Function
";
        let issues = check(src);
        // `If Two(1) > 0 Then` is inside `Main`, which starts on line 1.
        assert!(
            codes(&issues).contains(&"L13"),
            "expected L13: {:?}",
            issues
        );
        assert!(
            issues.iter().any(|i| i.code == "L13" && i.line > 0),
            "an expression call must still point at a line: {:?}",
            issues
        );
    }

    #[test]
    fn r19_call_inside_assign_and_nested_blocks_is_checked() {
        // Вложено: стойност на присвояване вътре в `For` вътре в `With`.
        let src = "\
Sub Main()
    Dim n As Long
    With Nothing
        For i = 1 To 2
            n = Two(1)
        Next i
    End With
End Sub

Private Function Two(ByVal a As Long, ByVal b As Long) As Long
    Two = a + b
End Function
";
        let issues = check(src);
        assert!(
            codes(&issues).contains(&"L13"),
            "expected L13: {:?}",
            issues
        );
    }

    #[test]
    fn r19_skips_member_calls_and_arrays_with_the_same_name() {
        // Лъжливи случаи, които НЕ бива да дават L13:
        //   * `Two` е процедура с 2 параметъра, но `coll.Add x` е член;
        //   * `Two(1)` върху променлива-масив не е извикване на процедурата.
        let src = "\
Sub Main()
    Dim Two(1) As Long
    Dim d As Object
    Set d = CreateObject(\"Scripting.Dictionary\")
    d.Add 1, 2
    Two(0) = 5
End Sub

Private Sub Two(ByVal a As Long, ByVal b As Long)
End Sub
";
        let issues = check(src);
        assert!(codes(&issues).is_empty(), "false L13: {:?}", issues);
    }

    #[test]
    fn r19_named_argument_fills_its_position() {
        // `Two(b:=2)` при `Sub Two(a, b)` подава втория параметър → `a` липсва.
        // И обратното: `Two(1, b:=2)` е пълно извикване.
        let missing_first = check(
            "\
Sub Main()
    Two b:=2
End Sub

Private Sub Two(ByVal a As Long, ByVal b As Long)
End Sub
",
        );
        assert!(
            codes(&missing_first).contains(&"L13"),
            "expected L13: {:?}",
            missing_first
        );

        let complete = check(
            "\
Sub Main()
    Two 1, b:=2
End Sub

Private Sub Two(ByVal a As Long, ByVal b As Long)
End Sub
",
        );
        assert!(
            codes(&complete).is_empty(),
            "named arg fills position 2: {:?}",
            complete
        );
    }

    #[test]
    fn r19_blank_argument_position_is_still_missing() {
        // `Two 1,` подава първия и **празна** втора позиция → Excel: грешка.
        let src = "\
Sub Main()
    Two 1,
End Sub

Private Sub Two(ByVal a As Long, ByVal b As Long)
End Sub
";
        let issues = check(src);
        assert!(
            codes(&issues).contains(&"L13"),
            "a blank position is not a value: {:?}",
            issues
        );
    }

    #[test]
    fn r19_unknown_named_argument_is_not_judged() {
        // `Range.Find(What:="*")` — named аргумент, който процедурата не
        // познава → най-вероятно е COM метод, не тя. Не се съди (false
        // positive е по-скъп от пропуснат бъг).
        let src = "\
Sub Main()
    Find What:=\"*\"
End Sub

Private Sub Find(ByVal a As Long)
End Sub
";
        let issues = check(src);
        assert!(
            codes(&issues).is_empty(),
            "unknown named arg must not be judged: {:?}",
            issues
        );
    }

    #[test]
    fn r19_property_get_is_not_a_procedure_call() {
        // `usrMeas(7)` е четене на свойство (Property Get), не извикване с
        // липсващ аргумент. `tests/parser_features.rs` ползва такава форма.
        let src = "\
Sub Main()
    Debug.Print usrMeas(7)
End Sub

Public Property Get usrMeas(ByVal usrId As Long, Optional ByVal unit As String = \"kg\") As Double
    usrMeas = usrId
End Property
";
        let issues = check(src);
        assert!(
            codes(&issues).is_empty(),
            "Property Get must not be judged: {:?}",
            issues
        );
    }

    // --- L3: литерално деление на нула --------------------------------------

    #[test]
    fn l3_literal_division_by_zero_is_error() {
        // L3 е текстово правило → в `lint_source`, не в `lint`.
        let issues = lint_source("Sub S()\n    x = 1 / 0\nEnd Sub\n");
        assert!(codes(&issues).contains(&"L3"), "{:?}", issues);
    }

    #[test]
    fn l3_variable_divisor_is_ok() {
        // `1 / d` където d е променлива — НЕ е compile-time грешка.
        let issues = lint_source(
            "Sub S()\n    Dim d As Double, x As Double\n    d = 0\n    x = 1 / d\nEnd Sub\n",
        );
        assert!(!codes(&issues).contains(&"L3"), "{:?}", issues);
    }

    #[test]
    fn l3_in_string_or_comment_is_ignored() {
        let issues = lint_source("Sub S()\n    Debug.Print \"1 / 0\"\n    ' x = 1 / 0\nEnd Sub\n");
        assert!(!codes(&issues).contains(&"L3"), "{:?}", issues);
    }

    // --- L4: Integer overflow -----------------------------------------------

    #[test]
    fn l4_integer_overflow_is_error() {
        let issues = check("Sub S()\n    Dim n As Integer\n    n = 40000\nEnd Sub\n");
        assert!(codes(&issues).contains(&"L4"), "{:?}", issues);
    }

    #[test]
    fn l4_long_is_fine() {
        let issues = check("Sub S()\n    Dim n As Long\n    n = 40000\nEnd Sub\n");
        assert!(!codes(&issues).contains(&"L4"), "{:?}", issues);
    }

    // --- L5: Public Type в .bas ---------------------------------------------

    #[test]
    fn l5_public_type_in_bas_is_error() {
        let issues = check("Public Type Point\n    x As Long\nEnd Type\n");
        assert!(codes(&issues).contains(&"L5"), "{:?}", issues);
    }

    #[test]
    fn l5_private_type_is_ok() {
        let issues = check("Private Type Point\n    x As Long\nEnd Type\n");
        assert!(!codes(&issues).contains(&"L5"), "{:?}", issues);
    }

    // --- L11: Len() с числов литерал ----------------------------------------

    #[test]
    fn l11_len_with_numeric_literal_is_error() {
        // Измерено: `Len(42)` е COMPILE ERROR в Excel.
        let issues = lint_source("Sub S()\n    Debug.Print Len(42)\nEnd Sub\n");
        assert!(codes(&issues).contains(&"L11"), "{:?}", issues);
    }

    #[test]
    fn l11_len_negative_literal_is_error() {
        let issues = lint_source("Sub S()\n    Debug.Print Len(-5)\nEnd Sub\n");
        assert!(codes(&issues).contains(&"L11"), "{:?}", issues);
    }

    #[test]
    fn l11_len_with_string_is_fine() {
        let issues = lint_source("Sub S()\n    Debug.Print Len(\"ABC\")\nEnd Sub\n");
        assert!(!codes(&issues).contains(&"L11"), "{:?}", issues);
    }

    #[test]
    fn l11_len_with_variable_is_fine() {
        // `Len(v)` където v е Variant → валидно (измерено: 5 / 2 / 4).
        let issues = lint_source(
            "Sub S()\n    Dim v As Variant\n    v = 42\n    Debug.Print Len(v)\nEnd Sub\n",
        );
        assert!(!codes(&issues).contains(&"L11"), "{:?}", issues);
    }

    #[test]
    fn l11_len_in_comment_and_string_is_ignored() {
        let issues = lint_source(
            "Sub S()\n    ' Len(42) in a comment\n    Debug.Print \"Len(42)\"\nEnd Sub\n",
        );
        assert!(!codes(&issues).contains(&"L11"), "{:?}", issues);
    }

    #[test]
    fn l11_len_dollar_suffix_is_detected() {
        // `Len$(42)` също е грешка (типовият суфикс не помага).
        let issues = lint_source("Sub S()\n    Debug.Print Len$(42)\nEnd Sub\n");
        assert!(codes(&issues).contains(&"L11"), "{:?}", issues);
    }

    #[test]
    fn l11_does_not_match_other_words_containing_len() {
        // `Silent(42)` / `myLen(42)` не трябва да дават L11.
        let issues = lint_source("Sub S()\n    Silent 42\n    Debug.Print myLen(42)\nEnd Sub\n");
        assert!(!codes(&issues).contains(&"L11"), "{:?}", issues);
    }

    #[test]
    fn l9_print_file_comma_between_args_is_error() {
        // Измерено: `Print #f, "A", "B"` → COMPILE ERROR в Excel.
        let src = "Sub S()\n    Dim f As Integer\n    Print #f, \"A\", \"B\"\nEnd Sub\n";
        let issues = lint_source(src);
        assert!(codes(&issues).contains(&"L9"), "{:?}", issues);
    }

    #[test]
    fn l9_semicolon_is_fine() {
        let src = "Sub S()\n    Dim f As Integer\n    Print #f, \"A\"; \"B\"\nEnd Sub\n";
        let issues = lint_source(src);
        assert!(!codes(&issues).contains(&"L9"), "{:?}", issues);
    }

    #[test]
    fn l9_debug_print_comma_is_fine() {
        // `Debug.Print` приема запетая — това е РАЗЛИКАТА с `Print #`.
        let src = "Sub S()\n    Debug.Print \"A\", \"B\"\nEnd Sub\n";
        let issues = lint_source(src);
        assert!(!codes(&issues).contains(&"L9"), "{:?}", issues);
    }

    #[test]
    fn l9_comma_inside_string_is_fine() {
        let src = "Sub S()\n    Dim f As Integer\n    Print #f, \"a,b\"\nEnd Sub\n";
        let issues = lint_source(src);
        assert!(!codes(&issues).contains(&"L9"), "{:?}", issues);
    }

    #[test]
    fn l10_print_file_without_args_is_error() {
        // Измерено: `Print #f` → COMPILE ERROR в Excel.
        let src = "Sub S()\n    Dim f As Integer\n    Print #f\nEnd Sub\n";
        let issues = lint_source(src);
        assert!(codes(&issues).contains(&"L10"), "{:?}", issues);
    }

    #[test]
    fn l10_print_file_with_empty_string_is_fine() {
        let src = "Sub S()\n    Dim f As Integer\n    Print #f, \"\"\nEnd Sub\n";
        let issues = lint_source(src);
        assert!(!codes(&issues).contains(&"L10"), "{:?}", issues);
    }

    #[test]
    fn l3_moved_to_lint_source() {
        // L3 също е текстово правило → вече е в lint_source.
        let issues = lint_source("Sub S()\n    x = 1 / 0\nEnd Sub\n");
        assert!(codes(&issues).contains(&"L3"), "{:?}", issues);
    }

    #[test]
    fn l8_public_enum_in_bas_is_error() {
        // Реален експеримент: Excel отваря VBE диалог и Application.Run виси.
        let issues = check("Public Enum Color\n    Red\nEnd Enum\n");
        assert!(codes(&issues).contains(&"L8"), "{:?}", issues);
    }

    #[test]
    fn l8_private_enum_in_bas_is_ok() {
        let issues = check("Private Enum Color\n    Red\nEnd Enum\n");
        assert!(!codes(&issues).contains(&"L8"), "{:?}", issues);
    }

    #[test]
    fn l8_enum_without_modifier_is_public_by_default() {
        // `Enum X` без модификатор = Public → също виси в Excel.
        let issues = check("Enum Color\n    Red\nEnd Enum\n");
        assert!(codes(&issues).contains(&"L8"), "{:?}", issues);
    }

    #[test]
    fn l8_public_enum_in_class_is_ok() {
        // В .cls `Public Enum` е нормално.
        let src = "VERSION 1.0 CLASS\nPublic Enum Color\n    Red\nEnd Enum\n";
        let issues = check(src);
        assert!(!codes(&issues).contains(&"L8"), "{:?}", issues);
    }

    // --- L6: Resume без On Error --------------------------------------------

    #[test]
    fn l6_resume_without_on_error_is_error() {
        let issues = check("Sub S()\n    Resume\nEnd Sub\n");
        assert!(codes(&issues).contains(&"L6"), "{:?}", issues);
    }

    #[test]
    fn l6_resume_with_on_error_is_ok() {
        let issues = check("Sub S()\n    On Error Resume Next\n    Resume\nEnd Sub\n");
        assert!(!codes(&issues).contains(&"L6"), "{:?}", issues);
    }

    // --- L2: недекларирани променливи ---------------------------------------

    #[test]
    fn l2_undeclared_variable_is_error() {
        let issues = check("Option Explicit\nSub S()\n    x = 5\nEnd Sub\n");
        assert!(codes(&issues).contains(&"L2"), "{:?}", issues);
    }

    #[test]
    fn l2_declared_variable_is_ok() {
        let issues = check("Option Explicit\nSub S()\n    Dim x As Long\n    x = 5\nEnd Sub\n");
        assert!(!codes(&issues).contains(&"L2"), "{:?}", issues);
    }

    #[test]
    fn l2_without_option_explicit_is_not_checked() {
        // Без `Option Explicit` VBA създава променливата автоматично.
        let issues = check("Sub S()\n    x = 5\nEnd Sub\n");
        assert!(!codes(&issues).contains(&"L2"), "{:?}", issues);
    }

    #[test]
    fn l2_function_params_and_return_are_known() {
        let src = "\
Option Explicit
Function Add(a As Long, b As Long) As Long
    Add = a + b
End Function
";
        let issues = check(src);
        assert!(!codes(&issues).contains(&"L2"), "{:?}", issues);
    }

    #[test]
    fn l2_enum_members_and_udts_are_known() {
        let src = "\
Option Explicit
Enum Color
    Red
End Enum
Private Type Point
    x As Long
End Type
Sub S()
    Dim p As Point
    p.x = Red
End Sub
";
        let issues = check(src);
        assert!(!codes(&issues).contains(&"L2"), "{:?}", issues);
    }

    #[test]
    fn l2_for_loop_variable_is_known() {
        let src = "\
Option Explicit
Sub S()
    For i = 1 To 5
        Debug.Print i
    Next i
End Sub
";
        let issues = check(src);
        assert!(!codes(&issues).contains(&"L2"), "{:?}", issues);
    }

    // --- L7 ---------------------------------------------------------------

    #[test]
    fn l7_missing_option_explicit_is_warning() {
        let src = "Sub S()\nEnd Sub\nSub T()\nEnd Sub\nSub U()\nEnd Sub\nSub V()\nEnd Sub\nSub W()\nEnd Sub\n";
        let m = crate::parser::parse(src).unwrap();
        let w = missing_option_explicit(&m, src);
        assert!(w.is_some());
        assert_eq!(w.unwrap().severity, Severity::Warning);
    }

    // --- has_errors -------------------------------------------------------

    #[test]
    fn has_errors_distinguishes_warning_from_error() {
        let warn = Issue {
            code: "L7",
            severity: Severity::Warning,
            line: 1,
            message: "x".into(),
        };
        let err = Issue {
            code: "L3",
            severity: Severity::Error,
            line: 1,
            message: "x".into(),
        };
        assert!(!has_errors(&[warn.clone()]));
        assert!(has_errors(&[warn, err]));
    }
}
