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
//! | L1 | `Type`/`Enum` след процедура | `Only comments may appear after End Sub` |
//! | L2 | Недекларирана променлива при `Option Explicit` | `Variable not defined` |
//! | L3 | `1 / 0` с литерали | `Division by zero` (**compile-time!**) |
//! | L4 | `Dim n As Integer` с литерал извън диапазона | `Constant expression not representable` |
//! | L5 | `Public Type` в стандартен `.bas` | runtime `0x800A9C68` през COM |
//! | L6 | `Resume` без `On Error` | `Resume without error` |
//! | L7 | Липсва `Option Explicit` | (warning, не блокира) |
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
fn find_len_numeric_literal(code: &str) -> Option<usize> {
    let lower = code.to_lowercase();
    let bytes = code.as_bytes();
    // Маска: `true` = вътре в низ (не анализираме).
    // ВАЖНО: без това `"Len(42)"` в низ дава фалшив L11.
    let mut in_str = vec![false; bytes.len()];
    {
        let mut s = false;
        for (i, &b) in bytes.iter().enumerate() {
            if b == b'"' {
                s = !s;
                in_str[i] = true; // самата кавичка също е „в низ"
            } else if s {
                in_str[i] = true;
            }
        }
    }
    let mut i = 0;
    while let Some(found) = lower[i..].find("len") {
        let start = i + found;
        let after_pos = start + 3;
        if after_pos > bytes.len() || in_str[start] {
            i = after_pos.min(bytes.len());
            continue;
        }
        // Граница: `Len` трябва да е цяла дума.
        let before_ok = start == 0 || !is_ident_char(bytes[start - 1]);
        if !before_ok {
            i = after_pos;
            continue;
        }
        // Пропускаме `$` (типов суфикс на Len$) и разстояния.
        let mut p = after_pos;
        if bytes.get(p) == Some(&b'$') {
            p += 1;
        }
        while bytes.get(p).is_some_and(|b| *b == b' ' || *b == b'\t') {
            p += 1;
        }
        if bytes.get(p) != Some(&b'(') {
            i = after_pos;
            continue;
        }
        p += 1;
        while bytes.get(p).is_some_and(|b| *b == b' ' || *b == b'\t') {
            p += 1;
        }
        // След `(` трябва да има ЦИФРА (за да е литерал).
        if bytes.get(p).is_some_and(|b| b.is_ascii_digit())
            || (bytes.get(p) == Some(&b'-') && bytes.get(p + 1).is_some_and(|b| b.is_ascii_digit()))
        {
            return Some(start);
        }
        i = after_pos;
    }
    None
}

fn is_ident_char(b: u8) -> bool {
    b.is_ascii_alphanumeric() || b == b'_'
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
fn has_literal_div_zero(code: &str) -> bool {
    let lower = code.to_lowercase();
    let bytes = lower.as_bytes();
    let mut in_str = false;
    let mut i = 0usize;
    while i < bytes.len() {
        let c = bytes[i];
        if c == b'"' {
            in_str = !in_str;
            i += 1;
            continue;
        }
        if in_str {
            i += 1;
            continue;
        }
        if c == b'/' || c == b'\\' {
            let mut j = i + 1;
            while j < bytes.len() && bytes[j] == b' ' {
                j += 1;
            }
            if j < bytes.len() && bytes[j] == b'0' {
                let after = bytes.get(j + 1).copied();
                let exact_zero = !matches!(after, Some(a) if a.is_ascii_alphanumeric() || a == b'.' || a == b'_');
                if exact_zero {
                    let mut k = i;
                    while k > 0 && bytes[k - 1] == b' ' {
                        k -= 1;
                    }
                    let has_lhs = k > 0
                        && (bytes[k - 1].is_ascii_alphanumeric()
                            || bytes[k - 1] == b')'
                            || bytes[k - 1] == b'"');
                    if has_lhs {
                        return true;
                    }
                }
            }
        }
        if lower[i..].starts_with("mod ") {
            let rest = lower[i + 4..].trim_start();
            let exact = rest.starts_with('0')
                && !matches!(rest.as_bytes().get(1), Some(a) if a.is_ascii_alphanumeric() || *a == b'.');
            if exact {
                return true;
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
            if let Stmt::Assign { target, value } = stmt {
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
        Stmt::Assign { target, value } => {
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
