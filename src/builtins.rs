//! Регистър на вградените функции.
//!
//! **Разширяване:** добавяш нова функция с ЕДИН ред в `REGISTRY` и я имплементираш
//! като обикновена `fn(&[VbaValue]) -> VbaResult<VbaValue>`. Няма нужда да пипаш
//! интерпретатора — той гледа само регистъра.
//!
//! Съглашение: името в регистъра е **lowercase** (VBA не е case-sensitive).

use std::collections::HashMap;
use std::sync::OnceLock;

use crate::date::{add_interval, diff_interval};
use crate::error::{VbaError, VbaResult};
use crate::value::VbaValue;

pub type BuiltinFn = fn(&[VbaValue]) -> VbaResult<VbaValue>;

/// **Глобални константи** (`vbNewLine`, `xlUp`, `vbNullString`, …).
///
/// VBA built-ins (не са променливи!), затова се резолвват едва когато името
/// НЕ е дефинирано в `Env` — така `Dim xlUp` или параметър с такова име
/// запазват приоритет (както в реален VBA).
///
/// `&'static str` за низовете (const-съвместимо; `String` се прави при lookup).
/// **Разширяване:** един ред `("vbThrough", ConstVal::S("…")),`.
#[derive(Debug, Clone, Copy)]
pub enum ConstVal {
    /// Числов код (`xlUp` = -4162).
    I(i64),
    /// Нисък низ (`vbNewLine`, `vbTab`).
    S(&'static str),
}

pub const CONSTANTS: &[(&str, ConstVal)] = &[
    // --- Стрингови константи ---
    ("vbnullstring", ConstVal::S("")),
    ("vbnewline", ConstVal::S("\r\n")),
    ("vbcrlf", ConstVal::S("\r\n")),
    ("vbcr", ConstVal::S("\r")),
    ("vblf", ConstVal::S("\n")),
    ("vbtab", ConstVal::S("\t")),
    ("vbback", ConstVal::S("\u{8}")),
    ("vbformfeed", ConstVal::S("\u{c}")),
    ("vbverticaltab", ConstVal::S("\u{b}")),
    // --- Err / Error handling ---
    // `vbObjectError` = -2147221504 (0x80040000 като i32). VBA конвенцията е
    // потребителските грешки да са `vbObjectError + N`, за да не се бъркат
    // със системните. Проверено срещу реален Excel (tests/excel_live/ProbeErr.bas).
    ("vbobjecterror", ConstVal::I(-2147221504)),
    // --- MsgBox (VbMsgBoxStyle) ---
    ("vbokonly", ConstVal::I(0)),
    ("vbyesno", ConstVal::I(4)),
    ("vbyesnocancel", ConstVal::I(3)),
    ("vbokcancel", ConstVal::I(1)),
    ("vbabortretryignore", ConstVal::I(2)),
    ("vbretrycancel", ConstVal::I(5)),
    // --- MsgBox (VbMsgBoxResult) ---
    ("vbok", ConstVal::I(1)),
    ("vbcancel", ConstVal::I(2)),
    ("vbabort", ConstVal::I(3)),
    ("vbretry", ConstVal::I(4)),
    ("vbignore", ConstVal::I(5)),
    ("vbyes", ConstVal::I(6)),
    ("vbno", ConstVal::I(7)),
    // --- MsgBox иконки (VbMsgBoxStyle) ---
    ("vbcritical", ConstVal::I(16)),
    ("vbquestion", ConstVal::I(32)),
    ("vbexclamation", ConstVal::I(48)),
    ("vbinformation", ConstVal::I(64)),
    // --- VarType ---
    ("vbempty", ConstVal::I(0)),
    ("vbnull", ConstVal::I(1)),
    ("vbinteger", ConstVal::I(2)),
    ("vblong", ConstVal::I(3)),
    ("vbsingle", ConstVal::I(4)),
    ("vbdouble", ConstVal::I(5)),
    ("vbcurrency", ConstVal::I(6)),
    ("vbdate", ConstVal::I(7)),
    ("vbstring", ConstVal::I(8)),
    ("vbobject", ConstVal::I(9)),
    ("vberror", ConstVal::I(10)),
    ("vbboolean", ConstVal::I(11)),
    // Дни от седмицата — за `Weekday(d, firstday)` и `WeekdayName`/`MonthName`.
    // VBA: vbSunday = 1 … vbSaturday = 7. Липсваха изцяло → `Weekday(d, vbMonday)`
    // гърмеше с "firstdayofweek must be 1..7 (got 0)".
    ("vbsunday", ConstVal::I(1)),
    ("vbmonday", ConstVal::I(2)),
    ("vbtuesday", ConstVal::I(3)),
    ("vbwednesday", ConstVal::I(4)),
    ("vbthursday", ConstVal::I(5)),
    ("vbfriday", ConstVal::I(6)),
    ("vbsaturday", ConstVal::I(7)),
    // `vbUseSystem` / `vbUseSystemDayOfWeek` — „вземи от locale-а“.
    ("vbusesystem", ConstVal::I(0)),
    ("vbusesystemdayofweek", ConstVal::I(0)),
    ("vbvariant", ConstVal::I(12)),
    ("vbdataobject", ConstVal::I(13)),
    ("vbdecimal", ConstVal::I(14)),
    ("vbbyte", ConstVal::I(17)),
    ("vbarray", ConstVal::I(8192)),
    // --- Файлови атрибути (за `GetAttr`/`SetAttr`) ---
    // Липсваха изцяло до 1.0.1, затова `GetAttr(f) = vbArchive` не можеше
    // да се напише. Виж `docs/ai/_FIXED.md`.
    ("vbnormal", ConstVal::I(0)),
    ("vbreadonly", ConstVal::I(1)),
    ("vbhidden", ConstVal::I(2)),
    ("vbsystem", ConstVal::I(4)),
    ("vbvolume", ConstVal::I(8)),
    ("vbdirectory", ConstVal::I(16)),
    ("vbarchive", ConstVal::I(32)),
    ("vbalias", ConstVal::I(64)),
    // --- Цветове (VbColorConstants) ---
    ("vbblack", ConstVal::I(0)),
    ("vbred", ConstVal::I(0xFF)),
    ("vbgreen", ConstVal::I(0xFF00)),
    ("vbyellow", ConstVal::I(0xFFFF)),
    ("vbblue", ConstVal::I(0xFF0000)),
    ("vbmagenta", ConstVal::I(0xFF00FF)),
    ("vbcyan", ConstVal::I(0xFFFF00)),
    ("vbwhite", ConstVal::I(0xFFFFFF)),
    // --- Excel: XlSearchOrder / XlSearchDirection / XlLookAt / XlLookIn ---
    ("xlbyrows", ConstVal::I(1)),
    ("xlbycolumns", ConstVal::I(2)),
    ("xlnext", ConstVal::I(1)),
    ("xlprevious", ConstVal::I(2)),
    ("xlwhole", ConstVal::I(1)),
    ("xlpart", ConstVal::I(2)),
    ("xlformulas", ConstVal::I(-4123)),
    ("xlvalues", ConstVal::I(-4163)),
    ("xlcomments", ConstVal::I(-4144)),
    // --- Excel: XlDirection ---
    ("xlup", ConstVal::I(-4162)),
    ("xldown", ConstVal::I(-4121)),
    ("xltoleft", ConstVal::I(-4159)),
    ("xltoright", ConstVal::I(-4161)),
    // --- Excel: XlInsertShiftDirection / XlDeleteShiftDirection ---
    ("xlshiftdown", ConstVal::I(-4121)),
    ("xlshifttoright", ConstVal::I(-4161)),
    // --- Excel: TextToColumns ---
    ("xldelimited", ConstVal::I(1)),
    ("xlfixedwidth", ConstVal::I(2)),
    // --- Excel: XlSheetVisibility ---
    ("xlsheethidden", ConstVal::I(0)),
    ("xlsheethiddenvisible", ConstVal::I(-1)),
    ("xlsheetveryhidden", ConstVal::I(2)),
    // --- Excel: XlFileFormat ---
    ("xlopenxmlworkbook", ConstVal::I(51)),
    ("xlopenxmlworkbookmacroenabled", ConstVal::I(52)),
    ("xlworkbooknormal", ConstVal::I(-4143)),
    // --- Excel: линия/граница ---
    ("xlthin", ConstVal::I(2)),
    ("xlcontinuous", ConstVal::I(1)),
    ("xlnone", ConstVal::I(-4142)),
    ("xlautomatic", ConstVal::I(-4105)),
    // --- Excel: XlSortOrder ---
    ("xlascending", ConstVal::I(1)),
    ("xldescending", ConstVal::I(2)),
    // --- Excel: XlCalculation ---
    ("xlcalculationmanual", ConstVal::I(-4135)),
    ("xlcalculationautomatic", ConstVal::I(-4105)),
    // --- Excel: XlAxisType ---
    // `xlValue` = 1 (XlAxisType). ВАЖНО: името е `xlvalue`, НЕ `xlavalue` —
    // печатна грешка в таблицата правеше `xlValue` тихо `Empty`, значи
    // `Debug.Print xlValue` не показваше нищо. Хванато при писане на
    // `docs/ai/constants/` (виж `_FIXED.md`, бъг 55).
    ("xlcategory", ConstVal::I(2)),
    ("xlvalue", ConstVal::I(1)),
    // --- Excel: XlLocationAs ---
    ("xllocationasnewsheet", ConstVal::I(1)),
    ("xllocationasobject", ConstVal::I(2)),
    // --- Excel: XlSheetVisibility (продължение) ---
    // `xlSheetVisible` е -1 (същата стойност като `True`).
    ("xlsheetvisible", ConstVal::I(-1)),
    // --- Excel: XlCellType (за SpecialCells; реалният код ги ползва често) ---
    ("xlcelltypevisible", ConstVal::I(12)),
    ("xlcelltypeblank", ConstVal::I(4)),
    ("xlcelltypelastcell", ConstVal::I(11)),
    ("xlcelltypeconstants", ConstVal::I(2)),
    ("xlcelltypeformulas", ConstVal::I(-4123)),
    // --- Excel: XlAutoFilterOperator (`xlOr` = 2 — ИЛИ между два критерия) ---
    // ВАЖНО: `xlAnd` е 1, `xlOr` е 2. Стойностите са от XlAutoFilterOperator.
    ("xland", ConstVal::I(1)),
    ("xlor", ConstVal::I(2)),
    // --- Excel: XlBordersIndex / XlEdge (`xlEdgeBottom` = 9) ---
    ("xledgebottom", ConstVal::I(9)),
    ("xledgetop", ConstVal::I(8)),
    ("xledgeleft", ConstVal::I(7)),
    ("xledgeright", ConstVal::I(10)),
    // --- VBA: CompareMethod (`vbTextCompare` = 1, `vbBinaryCompare` = 0) ---
    ("vbtextcompare", ConstVal::I(1)),
    ("vbbinarycompare", ConstVal::I(0)),
    ("vbdatabasecompare", ConstVal::I(2)),
    // --- ADO: CursorType (`adOpenStatic` = 3) — използва се без Dim ---
    ("adopenforwardonly", ConstVal::I(0)),
    ("adopenkeyset", ConstVal::I(1)),
    ("adopendynamic", ConstVal::I(2)),
    ("adopenstatic", ConstVal::I(3)),
    // --- ADO: LockType ---
    ("adlockreadonly", ConstVal::I(1)),
    ("adlockpessimistic", ConstVal::I(2)),
    ("adlockoptimistic", ConstVal::I(3)),
    ("adlockbatchoptimistic", ConstVal::I(4)),
];

/// Търсене в таблицата (линейно — 78 записа, без споделено състояние).
/// `VbaValue` не е `Sync` (съдържа `Rc`), затова НЕ ползваме `OnceLock<HashMap
/// <_, VbaValue>>` — само `&'static [(str, ConstVal)]`.
pub fn lookup_constant(name: &str) -> Option<VbaValue> {
    let lower = name.to_lowercase();
    CONSTANTS
        .iter()
        .find(|(n, _)| *n == lower)
        .map(|(_, v)| match v {
            ConstVal::I(n) => VbaValue::Int(*n),
            ConstVal::S(s) => VbaValue::Str(s.to_string()),
        })
}
/// **Ето тук добавяш нова вградена функция.** Пример: `("abs", bi_abs),`

pub const REGISTRY: &[(&str, BuiltinFn)] = &[
    // --- Числови ---
    ("abs", bi_abs),
    ("int", bi_int),
    ("fix", bi_fix),
    ("sqr", bi_sqr),
    ("round", bi_round),
    ("sgn", bi_sgn),
    ("log", bi_log),
    ("exp", bi_exp),
    ("sin", bi_sin),
    ("cos", bi_cos),
    ("tan", bi_tan),
    ("atn", bi_atn),
    ("rnd", bi_rnd),
    // --- Стрингови ---
    ("len", bi_len),
    ("left", bi_left),
    ("right", bi_right),
    ("mid", bi_mid),
    ("trim", bi_trim),
    ("ltrim", bi_ltrim),
    ("rtrim", bi_rtrim),
    ("ucase", bi_ucase),
    ("lcase", bi_lcase),
    ("chr", bi_chr),
    ("asc", bi_asc),
    ("chrw", bi_chrw),
    ("ascw", bi_ascw),
    ("val", bi_val),
    ("hex", bi_hex),
    ("oct", bi_oct),
    ("replace", bi_replace),
    ("split", bi_split),
    ("join", bi_join),
    ("instr", bi_instr),
    ("instrrev", bi_instrrev),
    ("string", bi_string),
    ("space", bi_space),
    ("strreverse", bi_strreverse),
    ("strcomp", bi_strcomp),
    // --- Масиви ---
    ("array", bi_array),
    ("lbound", bi_lbound),
    ("ubound", bi_ubound),
    // --- Форматиране ---
    ("format", bi_format),
    // --- Дати (OLE Automation serial) ---
    ("now", bi_now),
    ("date", bi_date),
    ("time", bi_time),
    ("timer", bi_timer),
    ("year", bi_year),
    ("month", bi_month),
    ("day", bi_day),
    ("hour", bi_hour),
    ("minute", bi_minute),
    ("second", bi_second),
    ("weekday", bi_weekday),
    ("weekdayname", bi_weekdayname),
    ("monthname", bi_monthname),
    ("dateadd", bi_dateadd),
    ("datediff", bi_datediff),
    ("dateserial", bi_dateserial),
    ("datevalue", bi_datevalue),
    ("timeserial", bi_timeserial),
    ("timevalue", bi_timevalue),
    ("cdate", bi_cdate),
    // --- Конверсии ---
    ("cint", bi_cint),
    ("clng", bi_clng),
    ("cdbl", bi_cdbl),
    ("cstr", bi_cstr),
    ("cbool", bi_cbool),
    ("cbyte", bi_cbyte),
    ("csng", bi_csng),
    // --- Проверки ---
    ("isempty", bi_isempty),
    ("isnull", bi_isnull),
    ("isnumeric", bi_isnumeric),
    ("isdate", bi_isdate),
    ("isarray", bi_isarray),
    ("isobject", bi_isobject),
    ("ismissing", bi_ismissing),
    ("iserror", bi_iserror),
    ("vartype", bi_vartype),
    ("typename", bi_typename),
    ("iif", bi_iif),
    // --- Интеракция ---
    // ВАЖНО: `msgbox`/`inputbox` НЕ са в REGISTRY — специални са в
    // `Interp::invoke`, защото пишат в `Interp::output`.
    ("beep", bi_beep),
    ("doevents", bi_doevents),
    ("randomize", bi_randomize),
];

/// Функции, които се изпълняват в `Interp::invoke` (не са чисти, защото
/// имат нужда от състояние: `self.files`, `self.output`).
///
/// ## ⚠️ ЗАЩО Е ТОЗИ СПИСЪК
///
/// `REGISTRY` съдържа **чисти** функции (без състояние). Файловите и
/// интерактивните функции не могат да са там — те се обработват в
/// `Interp::invoke` чрез `match`.
///
/// Този списък е **единственото място**, което казва „това име е вградено".
/// `is_builtin()` чете оттук, а тест `every_file_io_name_is_implemented`
/// проверява, че **всяко** име наистина работи. Така не можеш да добавиш име
/// без имплементация — тестът пада, не потребителят.
///
/// Точно този клас бъг се случи: `Environ`, `CurDir`, `FileDateTime`,
/// `GetAttr`, `Shell` бяха в `is_builtin()`, но НЕ бяха имплементирани →
/// линтерът ги приемаше, а runtime гърмеше с Err 35.
pub const FILE_IO_NAMES: &[&str] = &[
    // --- Файлов I/O ---
    "freefile",
    "eof",
    "lof",
    "loc",
    "dir",
    "filelen",
    "filecopy",
    "kill",
    "mkdir",
    "rmdir",
    // `Input$(n, #f)` — чете n знака от файла (каноничното „прочети целия CSV").
    // Същата функция като `Input` (суфиксът `$` е само тип; виж `lookup`).
    "input",
    // --- Файлова система / околна среда ---
    "curdir",
    "chdir",
    "setattr",
    "getattr",
    "filedatetime",
    "environ",
    // --- Процеси ---
    // `Shell` е VBA; `ShellWait` е добавка на емулатора (чака да завърши).
    // И двете са изключени по подразбиране — искат `--allow-shell`.
    "shell",
    "shellwait",
    // --- Интеракция (пишат в Interp::output) ---
    "msgbox",
    "inputbox",
];

/// Кеширана карта (built веднъж).
fn table() -> &'static HashMap<&'static str, BuiltinFn> {
    static T: OnceLock<HashMap<&'static str, BuiltinFn>> = OnceLock::new();
    T.get_or_init(|| {
        let mut m = HashMap::new();
        for (name, f) in REGISTRY {
            m.insert(*name, *f);
        }
        m
    })
}

pub fn lookup(name: &str) -> Option<BuiltinFn> {
    let lower = name.to_lowercase();
    if let Some(f) = table().get(lower.as_str()) {
        return Some(*f);
    }
    // VBA суфикс за тип: `Mid$`, `Left$`, `Chr$`, `Format$`, `CLng%`, `CDbl#`…
    // Същата функция, различен върнат тип.
    if let Some(stripped) = lower.strip_suffix(['$', '%', '&', '@', '!', '#']) {
        return table().get(stripped).copied();
    }
    None
}

pub fn is_builtin(name: &str) -> bool {
    if lookup(name).is_some() {
        return true;
    }
    // Функции със състояние (файлове, околна среда, интеракция).
    // ЕДИН източник на истината: `FILE_IO_NAMES`. Ако име е там, но не е
    // имплементирано в `Interp::invoke`, тестът
    // `every_stateful_builtin_is_implemented` пада.
    let lower = name.to_lowercase();
    let lower = lower
        .strip_suffix(['$', '%', '&', '@', '!', '#'])
        .unwrap_or(&lower);
    FILE_IO_NAMES.contains(&lower)
}

// ---------------------------------------------------------------------------
// Помощни
// ---------------------------------------------------------------------------

fn arg(args: &[VbaValue], i: usize, fname: &str) -> VbaResult<VbaValue> {
    args.get(i)
        .cloned()
        .ok_or_else(|| VbaError::runtime(format!("{}: missing argument #{}", fname, i + 1)))
}
// ---------------------------------------------------------------------------
// Имплементации
// ---------------------------------------------------------------------------

fn bi_abs(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Float(need_num(args, 0, "Abs")?.abs()))
}

/// VBA `Int` = floor (за разлика от `Fix`, който е trunc).
fn bi_int(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Int(need_num(args, 0, "Int")?.floor() as i64))
}

/// VBA `Fix` = truncate към нула.
fn bi_fix(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Int(need_num(args, 0, "Fix")?.trunc() as i64))
}

fn bi_len(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let v = arg(args, 0, "Len")?;
    // Excel: Len(Null) → Null (не 0, не 4). Пропуснато до 1.0.1.
    if matches!(v, VbaValue::Null) {
        return Ok(VbaValue::Null);
    }
    Ok(VbaValue::Int(v.as_string().chars().count() as i64))
}

fn bi_left(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let s = arg(args, 0, "Left")?.as_string();
    let raw = need_num(args, 1, "Left")?;
    // Excel: Left(s, -1) → Err 5 (Invalid procedure call or argument).
    // Преди 1.0.1 се приемаше за 0 и връщаше "".
    if raw < 0.0 {
        return Err(VbaError::runtime(
            "Err#5|Left|Invalid procedure call or argument: length < 0",
        ));
    }
    let n = raw as usize;
    Ok(VbaValue::Str(s.chars().take(n).collect()))
}

fn bi_right(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let s = arg(args, 0, "Right")?.as_string();
    let raw = need_num(args, 1, "Right")?;
    // Excel: Right(s, -1) → Err 5.
    if raw < 0.0 {
        return Err(VbaError::runtime(
            "Err#5|Right|Invalid procedure call or argument: length < 0",
        ));
    }
    let n = raw as usize;
    let chars: Vec<char> = s.chars().collect();
    let start = chars.len().saturating_sub(n);
    Ok(VbaValue::Str(chars[start..].iter().collect()))
}

fn bi_mid(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let s = arg(args, 0, "Mid")?.as_string();
    let raw_start = need_num(args, 1, "Mid")?;
    // Excel: Mid(s, 0) и Mid(s, -1) → Err 5. Преди 1.0.1 се приемаше за 1
    // и връщаше целия низ — тиха разлика.
    if raw_start < 1.0 {
        return Err(VbaError::runtime(
            "Err#5|Mid|Invalid procedure call or argument: start < 1",
        ));
    }
    let start = raw_start as usize; // 1-based
    let chars: Vec<char> = s.chars().collect();
    let from = start.saturating_sub(1);
    let result = if args.len() >= 3 {
        let raw_n = need_num(args, 2, "Mid")?;
        // Excel: отрицателна дължина → Err 5.
        if raw_n < 0.0 {
            return Err(VbaError::runtime(
                "Err#5|Mid|Invalid procedure call or argument: length < 0",
            ));
        }
        let n = raw_n as usize;
        chars[from.min(chars.len())..(from + n).min(chars.len())]
            .iter()
            .collect()
    } else {
        chars[from.min(chars.len())..].iter().collect()
    };
    Ok(VbaValue::Str(result))
}

fn bi_trim(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Str(
        arg(args, 0, "Trim")?.as_string().trim().to_string(),
    ))
}

fn bi_ltrim(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Str(
        arg(args, 0, "LTrim")?.as_string().trim_start().to_string(),
    ))
}

fn bi_rtrim(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Str(
        arg(args, 0, "RTrim")?.as_string().trim_end().to_string(),
    ))
}

/// VBA `Replace(expr, find, replace [, start [, count [, compare]]])`.
/// Поддържаме първите 3 задължителни аргумента; start/count/compare се игнорират.
/// VBA `Replace(expression, find, replace [, start [, count [, compare]]])`.
///
/// `start` е **1-базиран** (първият знак е 1). `count` = -1 означава „всички“.
/// `start > Len` връща целия низ непроменен.
///
/// Преди 1.0.1 `start` и `count` се игнорираха — `Replace("aXbXc", "X", "-", 1, 1)`
/// връщаше `"a-b-c"` вместо `"a-bXc"`. Виж `docs/ai/_FIXED.md`.
fn bi_replace(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let s = arg(args, 0, "Replace")?.as_string();
    let find = arg(args, 1, "Replace")?.as_string();
    let repl = arg(args, 2, "Replace")?.as_string();
    // start (1-based, default 1)
    let start = if args.len() >= 4 {
        args[3].as_int().unwrap_or(1).max(1) as usize
    } else {
        1
    };
    // count (default -1 = all)
    let count = if args.len() >= 5 {
        args[4].as_int().unwrap_or(-1)
    } else {
        -1
    };
    // compare: vbBinaryCompare = 0, vbTextCompare = 1
    let text_compare = if args.len() >= 6 {
        args[5].as_int().unwrap_or(0) == 1
    } else {
        false
    };

    if find.is_empty() || count == 0 {
        return Ok(VbaValue::Str(s));
    }
    // `start` е в знаци, не в байтове. Работим със знакови индекси.
    let chars: Vec<char> = s.chars().collect();
    if start > chars.len() {
        return Ok(VbaValue::Str(s));
    }
    let prefix: String = chars[..start - 1].iter().collect();
    let rest: String = chars[start - 1..].iter().collect();

    let max = if count < 0 {
        usize::MAX
    } else {
        count as usize
    };
    let mut out = String::with_capacity(s.len());
    let mut done = 0usize;

    if text_compare {
        // Сравнение без регистър: търсим с lowercase и режем по дължина в знаци.
        let hay_l: Vec<char> = rest.to_lowercase().chars().collect();
        let needle_l: Vec<char> = find.to_lowercase().chars().collect();
        let mut i = 0usize;
        while i < hay_l.len() {
            let hit = done < max
                && needle_l.len() <= hay_l.len() - i
                && hay_l[i..i + needle_l.len()] == needle_l[..];
            if hit {
                out.push_str(&repl);
                i += needle_l.len();
                done += 1;
            } else {
                // Използваме ОРИГИНАЛНИЯ знак, не lowercase.
                let orig: Vec<char> = rest.chars().collect();
                out.push(orig[i]);
                i += 1;
            }
        }
    } else {
        let mut i = 0usize;
        let n = rest.len();
        let fl = find.len();
        while i < n {
            let hit = done < max && rest[i..].starts_with(&find);
            if hit && fl > 0 {
                out.push_str(&repl);
                i += fl;
                done += 1;
            } else {
                // Взимаме цял знак (UTF-8), не байт.
                let ch = rest[i..].chars().next().unwrap();
                out.push(ch);
                i += ch.len_utf8();
            }
        }
    }
    Ok(VbaValue::Str(prefix + &out))
}

/// VBA `Split(expression [, delimiter [, limit [, compare]]])` → Variant() масив (0-based).
///
/// - `delimiter` по подразбиране е `" "` (интервал).
/// - `limit` = максимален брой **елементи** (не разделяния). `limit = -1` (или
///   пропуснат) = без ограничение. `limit = 2` на `"a,b,c"` дава `["a", "b,c"]`.
/// - `compare` = `vbBinaryCompare` (0, по подразбиране) или `vbTextCompare` (1).
///
/// Преди 1.0.1 `limit` и `compare` се игнорираха, а `Split("")` връщаше
/// празен масив вместо `[""]`. Виж `docs/ai/_FIXED.md`.
fn bi_split(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let s = arg(args, 0, "Split")?.as_string();
    let delim = if args.len() >= 2 {
        arg(args, 1, "Split")?.as_string()
    } else {
        " ".to_string()
    };
    let limit = if args.len() >= 3 {
        args[2].as_int().unwrap_or(-1)
    } else {
        -1
    };
    let text_compare = if args.len() >= 4 {
        args[3].as_int().unwrap_or(0) == 1
    } else {
        false
    };

    // VBA: Split("") → масив с ЕДИН празен низ, а не празен масив.
    if s.is_empty() {
        let parts = vec![VbaValue::Str(String::new())];
        return Ok(VbaValue::Array(std::rc::Rc::new(std::cell::RefCell::new(
            crate::value::VbaArrayData::with_lb(0, parts),
        ))));
    }

    // `limit` е в елементи. 0 → празен масив.
    if limit == 0 {
        return Ok(VbaValue::Array(std::rc::Rc::new(std::cell::RefCell::new(
            crate::value::VbaArrayData::with_lb(0, Vec::new()),
        ))));
    }

    let mut parts: Vec<VbaValue> = Vec::new();
    if delim.is_empty() {
        parts = s.chars().map(|c| VbaValue::Str(c.to_string())).collect();
    } else if text_compare {
        // Търсене без регистър, но резултатът запазва оригинала.
        let lowered = s.to_lowercase();
        let needle = delim.to_lowercase();
        let mut start = 0usize;
        let mut found = 0i64;
        let stop_after = if limit > 0 { limit - 1 } else { i64::MAX };
        let mut byte_start = 0usize;
        while found < stop_after {
            match lowered[start..].find(&needle) {
                Some(rel) => {
                    let abs = start + rel;
                    // Границите на съвпадението в ОРИГИНАЛНИЯ низ.
                    let before: String = lowered[..abs].chars().collect();
                    let nchars = before.chars().count();
                    let after: String = lowered[..abs + needle.len()].chars().collect();
                    let endchars = after.chars().count();
                    let o_start: usize = s
                        .char_indices()
                        .nth(nchars)
                        .map(|(b, _)| b)
                        .unwrap_or(s.len());
                    let o_end: usize = s
                        .char_indices()
                        .nth(endchars)
                        .map(|(b, _)| b)
                        .unwrap_or(s.len());
                    parts.push(VbaValue::Str(s[byte_start..o_start].to_string()));
                    byte_start = o_end;
                    start = abs + needle.len();
                    found += 1;
                }
                None => break,
            }
        }
        parts.push(VbaValue::Str(s[byte_start..].to_string()));
    } else {
        let mut iter = s.split(&delim);
        let stop_after = if limit > 0 { limit - 1 } else { i64::MAX };
        let mut collected = 0i64;
        while collected < stop_after {
            match iter.next() {
                Some(p) => {
                    parts.push(VbaValue::Str(p.to_string()));
                    collected += 1;
                }
                None => break,
            }
        }
        // Остатъкът е ЕДИН елемент (затова `limit` реже по елементи, не по
        // разделяния — това е разликата с повечето езици).
        let rest: Vec<&str> = iter.collect();
        if !rest.is_empty() {
            parts.push(VbaValue::Str(rest.join(&delim)));
        }
    }

    Ok(VbaValue::Array(std::rc::Rc::new(std::cell::RefCell::new(
        crate::value::VbaArrayData::with_lb(0, parts),
    ))))
}

/// VBA `Join(array [, delimiter])` — обратно на Split.
fn bi_join(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let delim = if args.len() >= 2 {
        arg(args, 1, "Join")?.as_string()
    } else {
        " ".to_string()
    };
    match arg(args, 0, "Join")? {
        VbaValue::Array(arr) => {
            let parts: Vec<String> = arr.borrow().items.iter().map(|v| v.as_string()).collect();
            Ok(VbaValue::Str(parts.join(&delim)))
        }
        VbaValue::Str(encoded) => {
            // Backwards-compat: стар формат с \u{1F}
            Ok(VbaValue::Str(
                encoded.split('\u{1F}').collect::<Vec<_>>().join(&delim),
            ))
        }
        other => Err(VbaError::runtime(format!(
            "Join: argument is not an array ({})",
            other.type_name()
        ))),
    }
}

/// VBA `InStr([start,] string1, string2 [, compare])` → 1-based индекс или 0.
/// Поддържаме и двете форми: 2 и 3 аргумента.
/// VBA `InStr([start,] string1, string2 [, compare])` — позиция на подниза.
///
/// `compare`: `vbBinaryCompare` (0, по подразбиране — case-sensitive) или
/// `vbTextCompare` (1 — case-insensitive).
///
/// Measure against real Excel: the 4th argument really does change the result:
///   InStr(1, "Hello", "L")                  -> 0
///   InStr(1, "Hello", "L", vbTextCompare)   -> 3
fn bi_instr(args: &[VbaValue]) -> VbaResult<VbaValue> {
    // VBA allows both `InStr(s, sub [, compare])` and
    // `InStr(start, s, sub [, compare])`.
    //
    // Формата се определя от ТИПА на първия аргумент, не от броя:
    //   InStr(число, s, sub)   → start-форма
    //   InStr(s, sub, compare) → 3-аргументна основна форма
    //
    // Преди 1.0.1 се гледаше само броят (`args.len() >= 3`), затова
    // `InStr("Hello", "L", vbTextCompare)` гърмеше с
    // "argument #1 is not a number". Виж `docs/ai/_FIXED.md`.
    let first_is_number = matches!(
        args.first(),
        Some(VbaValue::Int(_)) | Some(VbaValue::Float(_)) | Some(VbaValue::Bool(_))
    );

    let (start, hay, needle, compare) = if first_is_number && args.len() >= 3 {
        let s = need_num(args, 0, "InStr")?;
        // Excel: InStr(0, ...) → Err 5 (Invalid procedure call or argument).
        if s < 1.0 {
            return Err(VbaError::runtime(
                "Err#5|InStr|Invalid procedure call or argument: start must be >= 1",
            ));
        }
        (
            s as usize,
            arg(args, 1, "InStr")?.as_string(),
            arg(args, 2, "InStr")?.as_string(),
            args.get(3).and_then(|v| v.as_int()).unwrap_or(0),
        )
    } else {
        (
            1,
            arg(args, 0, "InStr")?.as_string(),
            arg(args, 1, "InStr")?.as_string(),
            args.get(2).and_then(|v| v.as_int()).unwrap_or(0),
        )
    };

    let found = find_at(&hay, &needle, start, compare != 0);
    Ok(VbaValue::Int(found.unwrap_or(0) as i64))
}

/// Търси `needle` в `hay`, започвайки от 1-based `start`. Връща 1-based
/// позиция или `None`. `ignore_case` = `vbTextCompare`.
///
/// Собствена реализация (не `str::find`), за да работи и двата режима и за да
/// е коректна с Unicode (`chars()`, не байтове).
fn find_at(hay: &str, needle: &str, start: usize, ignore_case: bool) -> Option<usize> {
    let h: Vec<char> = hay.chars().collect();
    let n: Vec<char> = needle.chars().collect();
    if start == 0 || start > h.len() || n.len() > h.len() {
        // Празен needle съвпада на всяка позиция (както в VBA).
        if n.is_empty() && start >= 1 && start <= h.len() + 1 {
            return Some(start);
        }
        return None;
    }
    let norm = |c: char| {
        if ignore_case {
            c.to_lowercase().next().unwrap_or(c)
        } else {
            c
        }
    };
    let last = h.len() - n.len(); // последен валиден начален индекс (0-based)
    for i in (start - 1)..=last {
        if (0..n.len()).all(|k| norm(h[i + k]) == norm(n[k])) {
            return Some(i + 1);
        }
    }
    None
}

/// VBA `InStrRev(string1, string2 [, start [, compare]])` — търси отзад напред.
///
/// ⚠️ `start` е **третият** аргумент (различен ред от `InStr`), и е 1-базиран.
/// Търсенето започва от този знак и върви назад. `start = -1` (или пропуснат)
/// означава от края.
///
/// Преди 1.0.1 `start` се игнорираше — виж `docs/ai/_FIXED.md`.
fn bi_instrrev(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let hay = arg(args, 0, "InStrRev")?.as_string();
    let needle = arg(args, 1, "InStrRev")?.as_string();
    let compare = args.get(3).and_then(|v| v.as_int()).unwrap_or(0);
    let h: Vec<char> = hay.chars().collect();
    let n: Vec<char> = needle.chars().collect();
    if n.len() > h.len() || n.is_empty() {
        return Ok(VbaValue::Int(0));
    }
    let norm = |c: char| {
        if compare != 0 {
            c.to_lowercase().next().unwrap_or(c)
        } else {
            c
        }
    };
    // `start` е 1-based и ограничава КРАЯ на търсения прозорец.
    // `start = -1` или липсващ → до края на низа.
    // `start = 0` → Excel: Err 5.
    let start = match args.get(2).and_then(|v| v.as_int()) {
        Some(s) if s == 0 => {
            return Err(VbaError::runtime(
                "Err#5|InStrRev|Invalid procedure call or argument: start cannot be 0",
            ))
        }
        Some(s) if s > 0 => (s as usize).min(h.len()),
        _ => h.len(),
    };
    if start == 0 {
        return Ok(VbaValue::Int(0));
    }
    // Последен валиден начален индекс, който се побира в прозореца `..start`.
    let last = match start.checked_sub(n.len()) {
        Some(v) => v,
        None => return Ok(VbaValue::Int(0)),
    };
    for i in (0..=last).rev() {
        if (0..n.len()).all(|k| norm(h[i + k]) == norm(n[k])) {
            return Ok(VbaValue::Int((i + 1) as i64));
        }
    }
    Ok(VbaValue::Int(0))
}

/// VBA `String(number, character)` → повторения.
fn bi_string(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let raw = need_num(args, 0, "String")?;
    // Excel: String(-1, ...) → Err 5.
    if raw < 0.0 {
        return Err(VbaError::runtime(
            "Err#5|String|Invalid procedure call or argument: negative count",
        ));
    }
    let n = raw as usize;
    let v = arg(args, 1, "String")?;
    // VBA: ако character е ЧИСЛО, то е код (String(3, 65) = "AAA").
    // Ако е низ, се взима първият му знак.
    // Преди 1.0.1 числото се стрингифицираше → String(3, 65) даваше "666".
    let ch = match &v {
        VbaValue::Int(i) => char::from_u32((*i).clamp(0, 255) as u32).unwrap_or(' '),
        VbaValue::Float(f) => char::from_u32((*f as i64).clamp(0, 255) as u32).unwrap_or(' '),
        other => other.as_string().chars().next().unwrap_or(' '),
    };
    Ok(VbaValue::Str(std::iter::repeat(ch).take(n).collect()))
}

/// VBA `Space(number)` → n интервала.
fn bi_space(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let raw = need_num(args, 0, "Space")?;
    // Excel: Space(-1) → Err 5.
    if raw < 0.0 {
        return Err(VbaError::runtime(
            "Err#5|Space|Invalid procedure call or argument: negative count",
        ));
    }
    let n = raw as usize;
    Ok(VbaValue::Str(" ".repeat(n)))
}

/// VBA `StrReverse(string)` → обърнат низ.
fn bi_strreverse(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let s = arg(args, 0, "StrReverse")?.as_string();
    Ok(VbaValue::Str(s.chars().rev().collect()))
}

/// VBA `StrComp(string1, string2 [, compare])` → -1 / 0 / 1.
/// VBA `StrComp(string1, string2 [, compare])` → -1 / 0 / 1.
///
/// `compare` = `vbBinaryCompare` (0, case-sensitive, по подразбиране) или
/// `vbTextCompare` (1). Измерено срещу реален Excel:
///   StrComp("a", "B")                 -> 1   (binary: 'a' > 'B')
///   StrComp("a", "B", vbTextCompare)  -> -1  (text: 'a' < 'b')
fn bi_strcomp(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let a = arg(args, 0, "StrComp")?.as_string();
    let b = arg(args, 1, "StrComp")?.as_string();
    let ignore_case = args.get(2).and_then(|v| v.as_int()).unwrap_or(0) != 0;
    let (a, b) = if ignore_case {
        (a.to_lowercase(), b.to_lowercase())
    } else {
        (a, b)
    };
    Ok(VbaValue::Int(match a.cmp(&b) {
        std::cmp::Ordering::Less => -1,
        std::cmp::Ordering::Equal => 0,
        std::cmp::Ordering::Greater => 1,
    }))
}

/// VBA `Array(a, b, c)` → Variant() масив (0-based).
fn bi_array(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let vec: Vec<VbaValue> = args.to_vec();
    Ok(VbaValue::Array(std::rc::Rc::new(std::cell::RefCell::new(
        crate::value::VbaArrayData::with_lb(0, vec),
    ))))
}

/// VBA `LBound(arr [, dim])` → долна граница.
fn bi_lbound(args: &[VbaValue]) -> VbaResult<VbaValue> {
    match arg(args, 0, "LBound")? {
        VbaValue::Array(arr) => {
            let dim = args.get(1).and_then(|v| v.as_int()).unwrap_or(1);
            let (res, ndims) = {
                let data = arr.borrow();
                (data.bounds(dim as usize), data.ndims)
            };
            match res {
                Some((l, _)) => Ok(VbaValue::Int(l)),
                None => Err(VbaError::runtime(format!(
                    "Err#9|LBound|Subscript out of range: dimension {} does not exist (array is {}-D)",
                    dim, ndims
                ))),
            }
        }
        other => Err(VbaError::runtime(format!(
            "Err#13|LBound|Type mismatch: argument is not an array ({})",
            other.type_name()
        ))),
    }
}

/// VBA `UBound(arr [, dim])` → горна граница.
fn bi_ubound(args: &[VbaValue]) -> VbaResult<VbaValue> {
    match arg(args, 0, "UBound")? {
        VbaValue::Array(arr) => {
            let dim = args.get(1).and_then(|v| v.as_int()).unwrap_or(1);
            let (res, ndims) = {
                let data = arr.borrow();
                (data.bounds(dim as usize), data.ndims)
            };
            match res {
                Some((_, u)) => Ok(VbaValue::Int(u)),
                None => Err(VbaError::runtime(format!(
                    "Err#9|UBound|Subscript out of range: dimension {} does not exist (array is {}-D)",
                    dim, ndims
                ))),
            }
        }
        other => Err(VbaError::runtime(format!(
            "Err#13|UBound|Type mismatch: argument is not an array ({})",
            other.type_name()
        ))),
    }
}

fn bi_ucase(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Str(
        arg(args, 0, "UCase")?.as_string().to_uppercase(),
    ))
}

fn bi_lcase(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Str(
        arg(args, 0, "LCase")?.as_string().to_lowercase(),
    ))
}

fn bi_chr(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let raw = need_num(args, 0, "Chr")?;
    // Excel: `Chr` приема 0..255 (ANSI). Извън това → Err 5
    // (Invalid procedure call or argument). Преди 1.0.1 `Chr(300)` работеше
    // и връщаше Unicode знака — виж `docs/ai/_FIXED.md`.
    if !(0.0..=255.0).contains(&raw) {
        return Err(VbaError::runtime(
            "Err#5|Chr|Invalid procedure call or argument: code must be in 0..255",
        ));
    }
    let ch = char::from_u32(raw as u32).unwrap_or('\u{FFFD}');
    Ok(VbaValue::Str(ch.to_string()))
}

/// VBA `ChrW(code)` — Unicode character from a code point.
///
/// Separate name in VBA because `Chr` is ANSI; here both take a code point.
/// Real code uses it for symbols: `ChrW(&H21B3)` is a continuation arrow.
fn bi_chrw(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let n = need_num(args, 0, "ChrW")?.max(0.0) as u32;
    let ch = char::from_u32(n).unwrap_or('\u{FFFD}');
    Ok(VbaValue::Str(ch.to_string()))
}

fn bi_asc(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let s = arg(args, 0, "Asc")?.as_string();
    // Excel: Asc("") → Err 5 (Invalid procedure call or argument).
    // Преди 1.0.1 връщаше 0.
    let ch = match s.chars().next() {
        Some(c) => c,
        None => {
            return Err(VbaError::runtime(
                "Err#5|Asc|Invalid procedure call or argument: empty string",
            ))
        }
    };
    Ok(VbaValue::Int(ch as i64))
}

/// VBA `AscW(string)` — Unicode code point of the first character.
fn bi_ascw(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let s = arg(args, 0, "AscW")?.as_string();
    Ok(VbaValue::Int(
        s.chars().next().map(|c| c as i64).unwrap_or(0),
    ))
}

fn need_num(args: &[VbaValue], i: usize, fname: &str) -> VbaResult<f64> {
    let v = arg(args, i, fname)?;
    v.as_number().ok_or_else(|| {
        VbaError::runtime(format!(
            "{}: argument #{} is not a number ({})",
            fname,
            i + 1,
            v.type_name()
        ))
    })
}

/// VBA `Hex(number)` → hex string without prefix (`Hex(255)` = `"FF"`).
///
/// Excel преобразува по 16-битов Integer, освен ако числото не е Long:
/// `Hex(-1)` = `"FFFF"`, `Hex(-1&)` = `"FFFFFFFF"`. Затова тук ползваме
/// 8 hex цифри само когато стойността не се побира в 16 бита.
///
/// Липсваше до 1.0.1 — виж `docs/ai/_BUGS.md` BUG 1.
fn bi_hex(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let n = need_num(args, 0, "Hex")? as i64;
    if (-32768..=65535).contains(&n) {
        Ok(VbaValue::Str(format!("{:X}", (n as i32) as u16)))
    } else {
        Ok(VbaValue::Str(format!("{:X}", (n as i32) as u32)))
    }
}

/// VBA `Oct(number)` → octal string without prefix (`Oct(8)` = `"10"`).
///
/// Липсваше до 1.0.1 — виж `docs/ai/_BUGS.md` BUG 1.
fn bi_oct(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let n = need_num(args, 0, "Oct")? as i64;
    if (-32768..=65535).contains(&n) {
        Ok(VbaValue::Str(format!("{:o}", (n as i32) as u16)))
    } else {
        Ok(VbaValue::Str(format!("{:o}", (n as i32) as u32)))
    }
}

/// VBA `Val` = парсва водещо число, спира при първия невалиден символ.
///
/// Разпознава и `&H`/`&O` префикси (hex/octal), както прави Excel:
/// `Val("&H10")` = 16, `Val("&O17")` = 15. Без това `Val` връщаше 0 за
/// низове, които Excel приема — виж `docs/ai/_BUGS.md` BUG 2.
fn bi_val(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let s = arg(args, 0, "Val")?.as_string();
    let trimmed = s.trim_start();

    // `&H` / `&O` префикс — Excel го приема, ние също.
    let lower = trimmed.to_ascii_lowercase();
    for (prefix, radix) in [("&h", 16u32), ("&o", 8u32)] {
        if let Some(rest) = lower.strip_prefix(prefix) {
            // Знакът се взема преди префикса в Excel (`-&H10`), но там
            // `&` вече е конкатенация; затова приемаме и `-` след префикса.
            let (neg, digits_src) = match rest.strip_prefix('-') {
                Some(r) => (true, r),
                None => (false, rest),
            };
            let take: String = digits_src
                .chars()
                .take_while(|c| c.is_digit(radix))
                .collect();
            if take.is_empty() {
                return Ok(VbaValue::Float(0.0));
            }
            let n = i64::from_str_radix(&take, radix).unwrap_or(0);
            return Ok(VbaValue::Float(if neg { -(n as f64) } else { n as f64 }));
        }
    }

    let mut end = 0;
    let mut seen_dot = false;
    for (i, c) in trimmed.chars().enumerate() {
        if c.is_ascii_digit() {
            end = i + 1;
        } else if c == '.' && !seen_dot {
            seen_dot = true;
            end = i + 1;
        } else if i == 0 && (c == '-' || c == '+') {
            end = i + 1;
        } else {
            break;
        }
    }
    let num = trimmed[..end].parse::<f64>().unwrap_or(0.0);
    Ok(VbaValue::Float(num))
}

/// VBA `Format(expression [, format])`.
///
/// Поддържаме най-честите формати:
/// - `"0"` / `"0.00"` — фиксирани десетични
/// - `"#,##0.00"` — с разделител за хиляди
/// - `"0%"` — процент
/// - `"yyyy-mm-dd"` / `"dd.mm.yyyy"` / `"hh:mm:ss"` / `"dddd"` / `"mmm"` — дати
///   (за `VbaValue::Date`, както и за низове, които се парсват като дата)
fn bi_format(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let val = arg(args, 0, "Format")?;
    if args.len() < 2 {
        return Ok(VbaValue::Str(val.as_string()));
    }
    let fmt = arg(args, 1, "Format")?.as_string();
    // Named date/time формати → конкретен формат с токени. Excel ги приема
    // и ги форматира по локала; ние ползваме фиксиран ISO-подобен вид.
    // Преди 1.0.1 `Format(d, "Long Date")` минаваше през токен-парсера и
    // даваше "Lo0g 15ate". Виж `docs/ai/_FIXED.md` BUG 21.
    let fmt = expand_named_date_format(&fmt);
    match val {
        VbaValue::Date(d) => Ok(VbaValue::Str(crate::date::format_date_serial(d, &fmt))),
        VbaValue::Int(_) | VbaValue::Float(_) => {
            let n = val.as_number().unwrap_or(0.0);
            // ------------------------------------------------------------------
            // Число + **date формат** → Excel го форматира КАТО ДАТА.
            //
            // Измерено в реален Excel 16.0 (`.tmp/excel-probe/`):
            //
            //   Format(45366, "yyyy-mm-dd")        -> "2024-03-15"
            //   Format(45366, "d")                 -> "15"
            //   Format(45366, "mm")                -> "03"
            //   Format(CDbl(date), "yyyy-mm-dd")   -> "2024-03-15"
            //   Format(1234.5, "#,##0.00")         -> "1,234.50"   (число)
            //   Format(1234.5, "Standard")         -> "1,234.50"   (число!)
            //
            // ⚠️ **Named форматите не са date формати**, макар да съдържат
            // букви: `"Standard"` има `d`, `"Currency"` има `n`. Затова
            // първо ги изключваме — `bi_format` ги е разширил към
            // `"#,##0.00"`/`"$#,##0.00"` в `expand_named_date_format`.
            // Без тази проверка `Format(1234.5, "Standard")` даваше
            // `0ta018ar18` (буква по буква като date токени).
            // ------------------------------------------------------------------
            if !is_named_numeric_format(&fmt) {
                if let Some(s) = crate::date::format_date_serial_checked(n, &fmt) {
                    return Ok(VbaValue::Str(s));
                }
            }
            Ok(VbaValue::Str(format_number(n, &fmt)))
        }
        // Низ, който е дата + date формат → форматираме като дата.
        VbaValue::Str(ref s) if looks_like_date_format(&fmt) => {
            match crate::date::parse_date_str(s) {
                Some(serial) => Ok(VbaValue::Str(crate::date::format_date_serial(serial, &fmt))),
                None => Ok(VbaValue::Str(val.as_string())),
            }
        }
        _ => Ok(VbaValue::Str(val.as_string())),
    }
}

/// Преобразува named date/time формат в конкретен токен-формат.
///
/// Excel форматира named форматите по локала. Емулаторът няма локал,
/// затова ползва фиксиран, чети-се-веднага вид. Това е **документирана
/// разлика**, не бъг — но е много по-добре от `"Lo0g 15ate"`.
fn expand_named_date_format(fmt: &str) -> String {
    match fmt.trim().to_lowercase().as_str() {
        "long date" => "dddd, mmmm d, yyyy".to_string(),
        "short date" => "dd/mm/yyyy".to_string(),
        "medium date" => "dd-mmm-yyyy".to_string(),
        "long time" => "hh:mm:ss".to_string(),
        "short time" => "hh:mm".to_string(),
        "medium time" => "hh:mm AM/PM".to_string(),
        _ => fmt.to_string(),
    }
}

/// Дали форматът е **named числов** формат (`"Standard"`, `"Currency"`, …).
///
/// Защо е нужно: `format_date_serial_checked` разпознава **всяка** буква
/// `d`/`m`/`y`/`n`/`s`/`h` като date токен. За `"Standard"` това значи
/// `d` → ден, `a`/`t`/`a`/`r` → остават, и резултатът е `0ta018ar18`.
/// Excel форматира `Format(1234.5, "Standard")` като **число** (`1,234.50`).
///
/// `expand_named_date_format` разширява само **date** имената, значи тези
/// остават тук непокътнати и трябва да се изключат явно.
fn is_named_numeric_format(fmt: &str) -> bool {
    matches!(
        fmt.trim().to_lowercase().as_str(),
        "general number"
            | "currency"
            | "fixed"
            | "standard"
            | "percent"
            | "scientific"
            | "yes/no"
            | "true/false"
            | "on/off"
    )
}

/// Дали форматът е **date/time** формат.
///
/// Работи върху думите на формата, не върху произволни букви: `"Long Date"`
/// съдържа `d`, но не е формат за дата с токени — за Excel това е
/// **named format**, който форматира дата по локала.
///
/// Преди 1.0.1 тази функция гледаше за `d`/`y`/`h` навсякъде, затова
/// `Format(d, "Long Date")` връщаше `"Lo0g 15ate"` — `n` и `d` от думите се
/// третираха като форматни токени. Виж `docs/ai/_FIXED.md` BUG 21.
fn looks_like_date_format(fmt: &str) -> bool {
    let lower = fmt.to_lowercase();
    // Named date formats: форматират дата, но НЕ по свои токени.
    if matches!(
        lower.trim(),
        "long date" | "short date" | "long time" | "short time" | "medium date" | "medium time"
    ) {
        return true;
    }
    // Токените се разпознават само в РЕДИЦИ от еднакви букви, не в думи.
    // `yyyy` е токен; `long` не е (там `n` не е токен, `g` не е).
    let has_run = |ch: char, min: usize| -> bool {
        let mut run = 0;
        for c in lower.chars() {
            if c == ch {
                run += 1;
                if run >= min {
                    return true;
                }
            } else {
                run = 0;
            }
        }
        false
    };
    lower.contains("am/pm")
        || lower.contains("h:mm")
        || lower.contains(":mm")
        || has_run('y', 2)   // yy, yyyy — но не самотно `y` в дума
        || has_run('d', 2)   // dd, ddd, dddd
        || has_run('m', 3)   // mmm, mmmm (mmm е име на месец)
        || lower.contains("nn") // минути (VBA: n = minute, m = month)
        || lower.contains("ss")
}

/// `Format(x, "General Number")` — най-краткото представяне, без
/// разделители за хиляди. Същото като `CStr` за числа.
fn general_number(value: f64) -> String {
    if value.fract() == 0.0 && value.abs() < 1e15 {
        format!("{}", value as i64)
    } else {
        // Rust печата `1234.5` като `1234.5` и `0.001` като `0.001` — същото
        // като Excel за разумни стойности.
        format!("{}", value)
    }
}

/// `Format(x, "Standard")` — `#,##0.00` с разделител за хиляди, 2 знака.
fn format_standard(value: f64) -> String {
    let neg = value < 0.0;
    let v = value.abs();
    let rounded = (v * 100.0).round() / 100.0;
    let s = format!("{:.2}", rounded);
    let (ip, fp) = match s.find('.') {
        Some(d) => (&s[..d], &s[d + 1..]),
        None => (s.as_str(), "00"),
    };
    let grouped = group_thousands(ip);
    let body = format!("{}.{}", grouped, fp);
    if neg {
        format!("-{}", body)
    } else {
        body
    }
}

/// `Format(x, "Currency")` — `$#,##0.00`, negative in parentheses.
///
/// ⚠️ Excel uses the **locale's** currency symbol. The emulator has no
/// locale, so it uses `$`. If your macro runs in a Bulgarian Excel, the
/// real output is `1 234,50 лв.` — this is a documented difference.
fn format_currency(value: f64) -> String {
    let neg = value < 0.0;
    let body = format_standard(value.abs());
    let with_symbol = format!("${}", body);
    if neg {
        format!("({})", with_symbol)
    } else {
        with_symbol
    }
}

/// Вмъква `,` на всеки три цифри отпред назад.
fn group_thousands(int_part: &str) -> String {
    let digits: Vec<char> = int_part.chars().collect();
    let mut out = String::with_capacity(digits.len() + digits.len() / 3);
    for (i, c) in digits.iter().enumerate() {
        if i > 0 && (digits.len() - i) % 3 == 0 {
            out.push(',');
        }
        out.push(*c);
    }
    out
}

fn format_number(value: f64, fmt: &str) -> String {
    // Named (predefined) formats — Excel ги приема за всеки числов аргумент.
    // Липсваха до 1.0.1: Format(1234.5, "Standard") даваше "1235" вместо
    // "1,234.50". Виж `docs/ai/_FIXED.md` BUG 20.
    match fmt.trim().to_lowercase().as_str() {
        "general number" | "general" | "" => return general_number(value),
        "fixed" => return format!("{:.2}", value),
        "standard" => return format_standard(value),
        "currency" => return format_currency(value),
        "percent" => return format!("{:.2}%", value * 100.0),
        "scientific" => return general_number(value),
        "yes/no" | "true/false" | "on/off" => {
            let on = value != 0.0;
            return match fmt.trim().to_lowercase().as_str() {
                "yes/no" => if on { "Yes" } else { "No" }.to_string(),
                "true/false" => if on { "True" } else { "False" }.to_string(),
                _ => if on { "On" } else { "Off" }.to_string(),
            };
        }
        _ => {}
    }

    // Percent
    if fmt.ends_with('%') {
        let decimals = fmt.trim_end_matches('%').matches('0').count();
        let decimals = decimals.saturating_sub(1); // изключваме водещата 0
        return format!("{:.*}%", decimals, value * 100.0);
    }

    let (int_fmt, dec_fmt) = match fmt.find('.') {
        Some(dot) => (&fmt[..dot], Some(&fmt[dot + 1..])),
        None => (fmt, None),
    };

    // `0` задължителни цифри, `#` незадължителни. За десетичните: `0` → винаги
    // се показва; `#` → само ако има смислена цифра.
    let dec_required = dec_fmt.map_or(0, |d| d.chars().filter(|c| *c == '0').count());
    let dec_optional = dec_fmt.map_or(0, |d| d.chars().filter(|c| *c == '#').count());

    // Закръгляме до ОБЩИЯ брой десетични позиции, после махаме незадължителните
    // нули от края (Excel прави точно това за `#`).
    //
    // ВАЖНО: `format!` в Rust закръгля БАНКЕРСКИ (1.25 → "1.2"), а Excel
    // закръгля ОТДАЛЕЧЕНО ОТ НУЛАТА (1.25 → "1.3") за `0`-формати.
    // Measured in real Excel: Format(1.25, "0.0") = "1.3".
    // Затова закръгляме сами преди форматирането.
    let total = dec_required + dec_optional;
    let factor = 10f64.powi(total as i32);
    let rounded = (value * factor).round() / factor;
    let mut s = format!("{:.*}", total, rounded);
    if dec_optional > 0 {
        if let Some(dot) = s.find('.') {
            // Махаме `#`-позициите, които са нули — но не повече от dec_optional
            // и никога под dec_required.
            let mut frac: String = s[dot + 1..].to_string();
            let keep_min = dec_required;
            while frac.len() > keep_min && frac.ends_with('0') {
                frac.pop();
            }
            s = if frac.is_empty() {
                s[..dot].to_string()
            } else {
                format!("{}.{}", &s[..dot], frac)
            };
        }
    }

    // Нулево подпълване на ЦЯЛАТА част според броя `0` в целочисления формат.
    let req_int = int_fmt.chars().filter(|c| *c == '0').count();
    if req_int > 0 {
        let (sign, rest) = if let Some(r) = s.strip_prefix('-') {
            ("-", r)
        } else {
            ("", s.as_str())
        };
        let (ip, fp) = match rest.find('.') {
            Some(d) => (&rest[..d], Some(&rest[d..])),
            None => (rest, None),
        };
        if ip.len() < req_int {
            let padded = format!("{}{}", "0".repeat(req_int - ip.len()), ip);
            s = match fp {
                Some(f) => format!("{}{}{}", sign, padded, f),
                None => format!("{}{}", sign, padded),
            };
        }
    }

    // Хиляден разделител
    if fmt.contains("#,##0") || fmt.contains("0,000") {
        return add_thousand_separators(&s);
    }
    s
}

fn add_thousand_separators(s: &str) -> String {
    let (int_part, dec_part) = match s.find('.') {
        Some(dot) => (&s[..dot], Some(&s[dot..])),
        None => (s, None),
    };
    let neg = int_part.starts_with('-');
    let digits = int_part.trim_start_matches('-');
    let mut out = String::new();
    for (i, c) in digits.chars().rev().enumerate() {
        if i > 0 && i % 3 == 0 {
            out.insert(0, ',');
        }
        out.insert(0, c);
    }
    if neg {
        out.insert(0, '-');
    }
    if let Some(d) = dec_part {
        out.push_str(d);
    }
    out
}

fn bi_cint(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let n = bankers_round(need_num(args, 0, "CInt")?);
    // Excel: 16-bit Integer. Извън диапазона → Err 6 (Overflow).
    // Без тази проверка `CInt(40000)` минаваше тук и гърмеше в Excel —
    // виж `docs/ai/_BUGS.md` BUG 3.
    if n < -32768.0 || n > 32767.0 {
        return Err(VbaError::runtime(
            "Err#6|CInt|Overflow: value does not fit in Integer (-32768..32767)",
        ));
    }
    Ok(VbaValue::Int(n as i64))
}

fn bi_clng(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let n = bankers_round(need_num(args, 0, "CLng")?);
    // Excel: 32-bit Long. Извън диапазона → Err 6 (Overflow).
    if n < -2147483648.0 || n > 2147483647.0 {
        return Err(VbaError::runtime(
            "Err#6|CLng|Overflow: value does not fit in Long (-2147483648..2147483647)",
        ));
    }
    Ok(VbaValue::Int(n as i64))
}

fn bi_cdbl(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Float(need_num(args, 0, "CDbl")?))
}

fn bi_cstr(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Str(arg(args, 0, "CStr")?.as_string()))
}

/// VBA `CBool(x)` → `True`/`False`.
///
/// Excel семантика (измерена):
/// | Вход | Резултат |
/// |---|---|
/// | число 0 | `False` |
/// | всяко друго число | `True` |
/// | `"True"` / `"False"` (без значение от регистъра) | `True` / `False` |
/// | числов низ (`"0"`, `"5"`) | `False` / `True` |
/// | друг низ (`"abc"`, `""`) | **Err 13** (Type mismatch) |
/// | `Null` | `Null` |
///
/// Преди 1.0.1 всеки нечислов низ беше `True` — включително `"False"`.
/// Виж `docs/ai/_BUGS.md` BUG 6.
fn bi_cbool(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let v = arg(args, 0, "CBool")?;
    match &v {
        VbaValue::Null => Ok(VbaValue::Null),
        VbaValue::Str(s) => {
            let t = s.trim();
            if t.eq_ignore_ascii_case("true") {
                return Ok(VbaValue::Bool(true));
            }
            if t.eq_ignore_ascii_case("false") {
                return Ok(VbaValue::Bool(false));
            }
            if let Ok(n) = t.parse::<f64>() {
                return Ok(VbaValue::Bool(n != 0.0));
            }
            Err(VbaError::runtime(
                "Err#13|CBool|Type mismatch: string is not a Boolean",
            ))
        }
        // За всичко останало `as_bool` вече дава VBA семантиката (0 = False).
        _ => Ok(VbaValue::Bool(v.as_bool())),
    }
}

/// VBA `CByte(x)` → 0..255 (грешка извън диапазона, както в VBA).
fn bi_cbyte(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let n = crate::builtins::need_num(args, 0, "CByte")?;
    if !(0.0..=255.0).contains(&n) {
        // Excel: Err 6 (Overflow). Беше 1 — виж `docs/ai/_BUGS.md` BUG 4.
        return Err(VbaError::runtime(
            "Err#6|CByte|Overflow: value must be in 0..255",
        ));
    }
    Ok(VbaValue::Int(n.round() as i64))
}

/// VBA `CSng(x)` → Single (тук `Float`, тъй като нямаме отделен тип Single).
fn bi_csng(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Float(crate::builtins::need_num(args, 0, "CSng")?))
}

// ---------------------------------------------------------------------------
// Дати
// ---------------------------------------------------------------------------

/// Текущо време като OLE serial — от системния часовник (без crate).
fn now_serial() -> f64 {
    use std::time::{SystemTime, UNIX_EPOCH};
    let secs_since_unix = match SystemTime::now().duration_since(UNIX_EPOCH) {
        Ok(d) => d.as_secs_f64(),
        Err(_) => 0.0,
    };
    // OLE epoch 1899-12-30 → Unix epoch 1970-01-01 = 25569 дни.
    const OLE_UNIX_OFFSET_DAYS: f64 = 25569.0;
    OLE_UNIX_OFFSET_DAYS + secs_since_unix / 86400.0
}

/// Аргумент като OLE serial (Date, числа, текст-дата).
fn need_date(args: &[VbaValue], i: usize, fname: &str) -> VbaResult<f64> {
    let v = arg(args, i, fname)?;
    v.as_date_serial().ok_or_else(|| {
        // Excel: несетируема дата → Err 13 (Type mismatch).
        // Преди 1.0.1 беше 1. Виж `docs/ai/_FIXED.md`.
        VbaError::runtime(format!(
            "Err#13|{}|Type mismatch: argument #{} is not a date ({})",
            fname,
            i + 1,
            v.type_name()
        ))
    })
}

fn bi_now(_args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Date(now_serial()))
}

/// `Date` — само датата (без време) от днес.
fn bi_date(_args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Date(now_serial().floor()))
}

/// `Time` — само времето (serial с цяла част 0).
fn bi_time(_args: &[VbaValue]) -> VbaResult<VbaValue> {
    let s = now_serial();
    Ok(VbaValue::Date(s - s.floor()))
}

/// `Timer` — секунди от полунощ (Single).
fn bi_timer(_args: &[VbaValue]) -> VbaResult<VbaValue> {
    let s = now_serial();
    Ok(VbaValue::Float((s - s.floor()) * 86400.0))
}

fn date_part_of(args: &[VbaValue], fname: &str) -> VbaResult<crate::date::DateTimeParts> {
    let serial = need_date(args, 0, fname)?;
    Ok(crate::date::parts_from_serial(serial))
}

fn bi_year(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Int(date_part_of(args, "Year")?.year))
}

fn bi_month(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Int(date_part_of(args, "Month")?.month))
}

fn bi_day(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Int(date_part_of(args, "Day")?.day))
}

fn bi_hour(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Int(date_part_of(args, "Hour")?.hour))
}

fn bi_minute(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Int(date_part_of(args, "Minute")?.minute))
}

fn bi_second(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Int(date_part_of(args, "Second")?.second))
}

/// `Weekday(date [, firstdayofweek])`.
fn bi_weekday(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let serial = need_date(args, 0, "Weekday")?;
    let raw = crate::date::weekday_sunday1(serial);
    let mut first = args.get(1).and_then(|v| v.as_int()).unwrap_or(1);
    // `vbUseSystem` / `vbUseSystemDayOfWeek` = 0 значи „вземи от locale-а“.
    // В Excel това е locale-зависимо; емулаторът няма locale и се държи
    // като US (Sunday-first), т.е. 0 → 1. Преди тук 0 се ОТХВЪРЛЯШЕ с
    // `firstdayofweek must be 1..7 (got 0)` — значи документираната
    // константа `vbUseSystem` чупеше `Weekday`. Виж `_FIXED.md`, бъг 56.
    if first == 0 {
        first = 1;
    }
    if !(1..=7).contains(&first) {
        return Err(VbaError::runtime(format!(
            "Weekday: firstdayofweek must be 1..7 (got {})",
            first
        )));
    }
    // Превръщаме така, че `first` да стане 1.
    Ok(VbaValue::Int((raw - first).rem_euclid(7) + 1))
}

/// `WeekdayName(weekday [, abbreviate])`.
fn bi_weekdayname(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let wd = arg(args, 0, "WeekdayName")?
        .as_int()
        .ok_or_else(|| VbaError::runtime("Err#13|WeekdayName|Type mismatch: expected a number"))?;
    // Excel: WeekdayName извън 1..7 → Err 5. Преди 1.0.1 приемаше и
    // връщаше Saturday за 0. Виж `docs/ai/_FIXED.md`.
    if !(1..=7).contains(&wd) {
        return Err(VbaError::runtime(
            "Err#5|WeekdayName|Invalid procedure call or argument: weekday must be 1..7",
        ));
    }
    let abbreviate = args.get(1).map(|v| v.as_bool()).unwrap_or(false);
    // `firstdayofweek` — трети аргумент. Ротира имената, така че
    // WeekdayName(1, False, vbMonday) = "Monday".
    //
    // Преди 1.0.1 се ИГНОРИРАШЕ: винаги "Sunday" за 1. Виж `_FIXED.md`.
    let mut first = args.get(2).and_then(|v| v.as_int()).unwrap_or(1);
    // `vbUseSystem` / `vbUseSystemDayOfWeek` = 0 → locale; тук = Sunday-first.
    if first == 0 {
        first = 1;
    }
    if !(1..=7).contains(&first) {
        return Err(VbaError::runtime(
            "Err#5|WeekdayName|Invalid procedure call or argument: firstdayofweek must be 1..7",
        ));
    }
    // `wd` е 1-based ОТНОСНО `first`. Вътрешно работим със "Sunday=1".
    let sunday_based = (wd - 1 + (first - 1)).rem_euclid(7) + 1;
    let name = if abbreviate {
        crate::date::weekday_name_short(sunday_based)
    } else {
        crate::date::weekday_name_full(sunday_based)
    };
    Ok(VbaValue::Str(name.to_string()))
}

/// `MonthName(month [, abbreviate])`.
fn bi_monthname(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let m = arg(args, 0, "MonthName")?
        .as_int()
        .ok_or_else(|| VbaError::runtime("Err#13|MonthName|Type mismatch: expected a number"))?;
    if !(1..=12).contains(&m) {
        // Excel: Err 5. Преди 1.0.1 беше 1.
        return Err(VbaError::runtime(
            "Err#5|MonthName|Invalid procedure call or argument: month must be 1..12",
        ));
    }
    let abbreviate = args.get(1).map(|v| v.as_bool()).unwrap_or(false);
    let name = if abbreviate {
        crate::date::month_name_short(m)
    } else {
        crate::date::month_name_full(m)
    };
    Ok(VbaValue::Str(name.to_string()))
}

fn bi_datevalue(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Date(need_date(args, 0, "DateValue")?.floor()))
}

fn bi_timevalue(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let serial = need_date(args, 0, "TimeValue")?;
    Ok(VbaValue::Date(serial - serial.floor()))
}

fn bi_dateserial(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let y = need_num(args, 0, "DateSerial")? as i64;
    let m = need_num(args, 1, "DateSerial")? as i64;
    let d = need_num(args, 2, "DateSerial")? as i64;
    // VBA навива извънредните месеци/дни: DateSerial(2024, 13, 1) = 2025-01-01.
    let mut serial = crate::date::overflow_serial(y, m, d);
    // Excel приема и час/минута/секунда (4-6 аргумента):
    //   DateSerial(2024, 1, 1, 1, 30) = 45292.0625
    //
    // Преди 1.0.1 те се ИГНОРИРАХА тихо — виж `docs/ai/_FIXED.md` BUG 24.
    if args.len() >= 4 {
        let h = need_num(args, 3, "DateSerial")? as i64;
        let mi = if args.len() >= 5 {
            need_num(args, 4, "DateSerial")? as i64
        } else {
            0
        };
        let se = if args.len() >= 6 {
            need_num(args, 5, "DateSerial")? as i64
        } else {
            0
        };
        serial += (h * 3600 + mi * 60 + se) as f64 / 86400.0;
    }
    Ok(VbaValue::Date(serial))
}

fn bi_timeserial(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let h = need_num(args, 0, "TimeSerial")? as i64;
    let m = need_num(args, 1, "TimeSerial")? as i64;
    let s = need_num(args, 2, "TimeSerial")? as i64;
    let total = h * 3600 + m * 60 + s;
    let frac = total.rem_euclid(86400) as f64 / 86400.0;
    Ok(VbaValue::Date(frac))
}

fn bi_cdate(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Date(need_date(args, 0, "CDate")?))
}

/// `DateAdd(interval, number, date)`.
fn bi_dateadd(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let interval = arg(args, 0, "DateAdd")?.as_string().to_lowercase();
    let n = need_num(args, 1, "DateAdd")? as i64;
    let serial = need_date(args, 2, "DateAdd")?;
    let p = crate::date::parts_from_serial(serial);
    let frac = serial - serial.floor();
    Ok(VbaValue::Date(add_interval(&interval, n, p, frac)?))
}

/// `DateDiff(interval, date1, date2 [, firstdayofweek])`.
fn bi_datediff(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let interval = arg(args, 0, "DateDiff")?.as_string().to_lowercase();
    let d1 = need_date(args, 1, "DateDiff")?;
    let d2 = need_date(args, 2, "DateDiff")?;
    let first = args.get(3).and_then(|v| v.as_int()).unwrap_or(1);
    Ok(VbaValue::Int(diff_interval(&interval, d1, d2, first)?))
}

fn bi_sqr(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let n = need_num(args, 0, "Sqr")?;
    if n < 0.0 {
        // Excel: Err 5 (Invalid procedure call or argument). Беше 1 —
        // виж `docs/ai/_BUGS.md` BUG 4.
        return Err(VbaError::runtime(
            "Err#5|Sqr|Invalid procedure call or argument: negative argument",
        ));
    }
    Ok(VbaValue::Float(n.sqrt()))
}

fn bi_round(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let n = need_num(args, 0, "Round")?;
    let digits = if args.len() >= 2 {
        need_num(args, 1, "Round")?.max(0.0) as i32
    } else {
        0
    };
    let factor = 10f64.powi(digits);
    Ok(VbaValue::Float(bankers_round(n * factor) / factor))
}

fn bi_isempty(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Bool(matches!(
        arg(args, 0, "IsEmpty")?,
        VbaValue::Empty
    )))
}

fn bi_isnull(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Bool(matches!(
        arg(args, 0, "IsNull")?,
        VbaValue::Null
    )))
}

fn bi_isnumeric(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Bool(
        arg(args, 0, "IsNumeric")?.as_number().is_some(),
    ))
}

fn bi_typename(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Str(
        arg(args, 0, "TypeName")?.type_name().to_string(),
    ))
}

/// VBA `IIf(cond, trueval, falseval)` — eager по природа.
fn bi_iif(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let cond = arg(args, 0, "IIf")?.as_bool();
    if cond {
        arg(args, 1, "IIf")
    } else {
        arg(args, 2, "IIf")
    }
}

// ---------------------------------------------------------------------------
// Проверки на типове (IsDate/IsArray/IsObject/IsMissing/IsError/VarType)
// ---------------------------------------------------------------------------

/// VBA `IsDate(x)` — може ли `x` да се интерпретира като дата?
///
/// `IsDate` е ТИПОВА проверка: число НЕ е дата (дори да е валиден OLE serial),
/// а низ е дата само ако се парсва. `VbaValue::Date` винаги е дата.
fn bi_isdate(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let v = arg(args, 0, "IsDate")?;
    let ok = match &v {
        VbaValue::Date(_) => true,
        VbaValue::Str(s) => crate::date::parse_date_str(s).is_some(),
        _ => false,
    };
    Ok(VbaValue::Bool(ok))
}

fn bi_isarray(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Bool(matches!(
        arg(args, 0, "IsArray")?,
        VbaValue::Array(_)
    )))
}

fn bi_isobject(args: &[VbaValue]) -> VbaResult<VbaValue> {
    // Excel: IsObject(Nothing) = True — `Nothing` е обектна референция,
    // макар и празна. Преди 1.0.1 връщаше False. Виж `_FIXED.md`.
    Ok(VbaValue::Bool(matches!(
        arg(args, 0, "IsObject")?,
        VbaValue::Object(_) | VbaValue::Nothing
    )))
}

/// `IsMissing` — истински само за наистина пропуснат `Optional` аргумент.
/// Емулаторът не пази такъв флаг, затова `Empty` е добро приближение
/// (`IsMissing(x)` се ползва точно върху неизпратен optional).
fn bi_ismissing(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Bool(matches!(
        arg(args, 0, "IsMissing")?,
        VbaValue::Empty
    )))
}

/// `IsError` — `VbaValue` няма error стойност (грешките са `Result::Err`).
fn bi_iserror(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let _ = arg(args, 0, "IsError")?;
    Ok(VbaValue::Bool(false))
}

/// `VarType(x)` → VBA `VbVarType` код (съвпада с `vb*` константите).
fn bi_vartype(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let code = match arg(args, 0, "VarType")? {
        VbaValue::Empty => 0,            // vbEmpty
        VbaValue::Null => 1,             // vbNull
        VbaValue::Int(_) => 3,           // vbLong
        VbaValue::Float(_) => 5,         // vbDouble
        VbaValue::Date(_) => 7,          // vbDate
        VbaValue::Str(_) => 8,           // vbString
        VbaValue::Object(_) => 9,        // vbObject
        VbaValue::Nothing => 9,          // vbObject
        VbaValue::Bool(_) => 11,         // vbBoolean
        VbaValue::Array(_) => 12 | 8192, // vbVariant + vbArray
    };
    Ok(VbaValue::Int(code))
}

// ---------------------------------------------------------------------------
// Интеракция — плейсхолдъри (в тест няма кой да натисне бутон)
// ---------------------------------------------------------------------------
//
// ВАЖНО: `MsgBox`/`InputBox` НЕ са тук — те пишат в изхода на интерпретатора
// (`Interp::output`), а builtin няма достъп до него. Затова са специални
// случаи в `Interp::invoke` (както `Err.Raise`).

fn bi_beep(_args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Empty)
}

fn bi_doevents(_args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Empty)
}

/// Споделено състояние на PRNG-то за `Rnd` и `Randomize`.
///
/// `last` е последното върнато число — нужно за `Rnd(0)`, което по VBA
/// повтаря последния резултат (не генерира нов).
struct RndState {
    seed: u64,
    last: f64,
}

/// Единственото глобално състояние. И `Rnd`, и `Randomize` работят върху него,
/// затова `Randomize` реално влияе на следващите `Rnd` (както в VBA).
fn rnd_state() -> &'static std::sync::Mutex<RndState> {
    use std::sync::{Mutex, OnceLock};
    static STATE: OnceLock<Mutex<RndState>> = OnceLock::new();
    STATE.get_or_init(|| {
        Mutex::new(RndState {
            seed: 0x2545_F491_4F6C_DD1D,
            last: 0.0,
        })
    })
}

fn bi_randomize(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let mut s = rnd_state()
        .lock()
        .map_err(|_| VbaError::runtime("Randomize: lock"))?;
    // `Randomize(n)` — детерминистичен seed; `Randomize` — от часовника.
    s.seed = match args.first().and_then(|v| v.as_number()) {
        Some(n) => (n.to_bits()).wrapping_mul(0x9E37_79B9_7F4A_7C15) | 1,
        None => {
            let nanos = std::time::SystemTime::now()
                .duration_since(std::time::UNIX_EPOCH)
                .map(|d| d.as_nanos() as u64)
                .unwrap_or(0x2545_F491_4F6C_DD1D);
            nanos | 1
        }
    };
    Ok(VbaValue::Empty)
}

/// VBA `Rnd[(n)]`:
/// - без аргумент или `n > 0` → следващо случайно в [0, 1)
/// - `n = 0` → **същото** като последното генерирано (не ново!)
/// - `n < 0` → ново число от фиксиран seed (еднакво при всяко викане)
///
/// `n = 0` и `n < 0` бяха ИГНОРИРАНИ преди (функцията приемаше `_args`) —
/// затова `Rnd(-1)` даваше различно число при всяко викане, а `Rnd(0)` не
/// повтаряше последното. Измерено срещу реален Excel: `Rnd(-1)` е еднакво
/// всеки път, `Rnd(0)` връща предишното, а `Randomize` влияе на следващите.
fn bi_rnd(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let mut s = rnd_state()
        .lock()
        .map_err(|_| VbaError::runtime("Rnd: lock"))?;

    if let Some(n) = args.first().and_then(|v| v.as_number()) {
        // `Rnd(0)` — повтаря последния резултат, НЕ генерира нов.
        if n == 0.0 {
            return Ok(VbaValue::Float(s.last));
        }
        // `Rnd(< 0)` — фиксиран seed: същото число при всяко викане.
        if n < 0.0 {
            s.seed = (n.to_bits()).wrapping_mul(0x9E37_79B9_7F4A_7C15) | 1;
        }
    }

    // xorshift64*
    let mut x = s.seed.max(1);
    x ^= x >> 12;
    x ^= x << 25;
    x ^= x >> 27;
    s.seed = x;
    let v = x.wrapping_mul(0x2545_F491_4F6C_DD1D);
    let f = (v >> 11) as f64 / (1u64 << 53) as f64;
    s.last = f;
    Ok(VbaValue::Float(f))
}

/// VBA `Sgn(n)` → -1, 0 или 1.
fn bi_sgn(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let n = need_num(args, 0, "Sgn")?;
    Ok(VbaValue::Int(if n > 0.0 {
        1
    } else if n < 0.0 {
        -1
    } else {
        0
    }))
}

/// VBA `Log(x)` = натурален логаритъм (не десетичен!).
fn bi_log(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let n = need_num(args, 0, "Log")?;
    if n <= 0.0 {
        // Excel: Err 5 (Invalid procedure call or argument). Беше 1.
        return Err(VbaError::runtime(
            "Err#5|Log|Invalid procedure call or argument: argument must be > 0",
        ));
    }
    Ok(VbaValue::Float(n.ln()))
}

fn bi_exp(args: &[VbaValue]) -> VbaResult<VbaValue> {
    let r = need_num(args, 0, "Exp")?.exp();
    // Excel: Overflow (Err 6) над ~709.6936798. Без проверката ставаше
    // `Infinity` с Err.Number = 0 — виж `docs/ai/_BUGS.md` BUG 8.
    if !r.is_finite() {
        return Err(VbaError::runtime(
            "Err#6|Exp|Overflow: result is too large for a Double",
        ));
    }
    Ok(VbaValue::Float(r))
}

fn bi_sin(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Float(need_num(args, 0, "Sin")?.sin()))
}

fn bi_cos(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Float(need_num(args, 0, "Cos")?.cos()))
}

fn bi_tan(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Float(need_num(args, 0, "Tan")?.tan()))
}

/// VBA `Atn(x)` = арктангенс.
fn bi_atn(args: &[VbaValue]) -> VbaResult<VbaValue> {
    Ok(VbaValue::Float(need_num(args, 0, "Atn")?.atan()))
}

/// Banker's rounding (round-half-to-even), както прави VBA за CInt/CLng.
fn bankers_round(x: f64) -> f64 {
    let r = x.round();
    if (x.fract().abs() - 0.5).abs() < f64::EPSILON {
        if (r as i64) % 2 == 0 {
            r
        } else {
            r - x.signum()
        }
    } else {
        r
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn abs_positive() {
        assert_eq!(bi_abs(&[VbaValue::Int(-5)]).unwrap(), VbaValue::Float(5.0));
    }

    #[test]
    fn int_floors() {
        assert_eq!(bi_int(&[VbaValue::Float(1.7)]).unwrap(), VbaValue::Int(1));
        assert_eq!(bi_int(&[VbaValue::Float(-1.7)]).unwrap(), VbaValue::Int(-2));
    }

    #[test]
    fn fix_truncs() {
        assert_eq!(bi_fix(&[VbaValue::Float(-1.7)]).unwrap(), VbaValue::Int(-1));
    }

    #[test]
    fn mid_1_based() {
        let out = bi_mid(&[
            VbaValue::Str("abcdef".into()),
            VbaValue::Int(2),
            VbaValue::Int(3),
        ])
        .unwrap();
        assert_eq!(out, VbaValue::Str("bcd".into()));
    }

    #[test]
    fn cint_is_bankers() {
        assert_eq!(bi_cint(&[VbaValue::Float(0.5)]).unwrap(), VbaValue::Int(0));
        assert_eq!(bi_cint(&[VbaValue::Float(1.5)]).unwrap(), VbaValue::Int(2));
        assert_eq!(bi_cint(&[VbaValue::Float(2.5)]).unwrap(), VbaValue::Int(2));
        assert_eq!(bi_cint(&[VbaValue::Float(3.5)]).unwrap(), VbaValue::Int(4));
    }

    #[test]
    fn val_parses_leading_number() {
        assert_eq!(
            bi_val(&[VbaValue::Str("12.5abc".into())]).unwrap(),
            VbaValue::Float(12.5)
        );
        assert_eq!(
            bi_val(&[VbaValue::Str("  -3".into())]).unwrap(),
            VbaValue::Float(-3.0)
        );
    }

    // -------- Нови: Math --------
    #[test]
    fn sgn_returns_minus_one_zero_one() {
        assert_eq!(bi_sgn(&[VbaValue::Int(-5)]).unwrap(), VbaValue::Int(-1));
        assert_eq!(bi_sgn(&[VbaValue::Int(0)]).unwrap(), VbaValue::Int(0));
        assert_eq!(bi_sgn(&[VbaValue::Float(3.7)]).unwrap(), VbaValue::Int(1));
    }

    #[test]
    fn log_is_natural() {
        // ln(e) = 1
        let r = bi_log(&[VbaValue::Float(std::f64::consts::E)]).unwrap();
        if let VbaValue::Float(f) = r {
            assert!((f - 1.0).abs() < 1e-10);
        } else {
            panic!("expected Float");
        }
    }

    #[test]
    fn exp_inverts_log() {
        let r = bi_exp(&[VbaValue::Float(2.0)]).unwrap();
        if let VbaValue::Float(f) = r {
            assert!((f - std::f64::consts::E.powi(2)).abs() < 1e-10);
        } else {
            panic!("expected Float");
        }
    }

    #[test]
    fn atn_of_zero_is_zero() {
        let r = bi_atn(&[VbaValue::Float(0.0)]).unwrap();
        if let VbaValue::Float(f) = r {
            assert!(f.abs() < 1e-15);
        } else {
            panic!("expected Float");
        }
    }

    #[test]
    fn rnd_returns_in_range() {
        for _ in 0..20 {
            let r = bi_rnd(&[]).unwrap();
            if let VbaValue::Float(f) = r {
                assert!((0.0..1.0).contains(&f), "rnd = {}", f);
            } else {
                panic!("expected Float");
            }
        }
    }

    // -------- Нови: String --------
    #[test]
    fn replace_basic() {
        let r = bi_replace(&[
            VbaValue::Str("hello world".into()),
            VbaValue::Str("world".into()),
            VbaValue::Str("VBA".into()),
        ])
        .unwrap();
        assert_eq!(r, VbaValue::Str("hello VBA".into()));
    }

    #[test]
    fn instr_returns_1_based() {
        assert_eq!(
            bi_instr(&[VbaValue::Str("abcdef".into()), VbaValue::Str("cd".into())]).unwrap(),
            VbaValue::Int(3)
        );
        assert_eq!(
            bi_instr(&[VbaValue::Str("abcdef".into()), VbaValue::Str("zz".into())]).unwrap(),
            VbaValue::Int(0)
        );
    }

    #[test]
    fn instr_with_start() {
        assert_eq!(
            bi_instr(&[
                VbaValue::Int(3),
                VbaValue::Str("a-b-c-d".into()),
                VbaValue::Str("-".into())
            ])
            .unwrap(),
            VbaValue::Int(4)
        );
    }

    #[test]
    fn instrrev_finds_last() {
        assert_eq!(
            bi_instrrev(&[VbaValue::Str("a-b-c-d".into()), VbaValue::Str("-".into())]).unwrap(),
            VbaValue::Int(6)
        );
    }

    #[test]
    fn string_repeats() {
        assert_eq!(
            bi_string(&[VbaValue::Int(5), VbaValue::Str("*".into())]).unwrap(),
            VbaValue::Str("*****".into())
        );
    }

    #[test]
    fn space_returns_blanks() {
        assert_eq!(
            bi_space(&[VbaValue::Int(3)]).unwrap(),
            VbaValue::Str("   ".into())
        );
    }

    #[test]
    fn strreverse_reverses() {
        assert_eq!(
            bi_strreverse(&[VbaValue::Str("abcd".into())]).unwrap(),
            VbaValue::Str("dcba".into())
        );
    }

    #[test]
    fn strcomp_returns_ordering() {
        assert_eq!(
            bi_strcomp(&[VbaValue::Str("a".into()), VbaValue::Str("b".into())]).unwrap(),
            VbaValue::Int(-1)
        );
        assert_eq!(
            bi_strcomp(&[VbaValue::Str("a".into()), VbaValue::Str("a".into())]).unwrap(),
            VbaValue::Int(0)
        );
        assert_eq!(
            bi_strcomp(&[VbaValue::Str("b".into()), VbaValue::Str("a".into())]).unwrap(),
            VbaValue::Int(1)
        );
    }

    #[test]
    fn split_and_join_roundtrip() {
        let split = bi_split(&[VbaValue::Str("a,b,c".into()), VbaValue::Str(",".into())]).unwrap();
        let join = bi_join(&[split, VbaValue::Str("|".into())]).unwrap();
        assert_eq!(join, VbaValue::Str("a|b|c".into()));
    }

    #[test]
    fn ltrim_and_rtrim() {
        assert_eq!(
            bi_ltrim(&[VbaValue::Str("  x  ".into())]).unwrap(),
            VbaValue::Str("x  ".into())
        );
        assert_eq!(
            bi_rtrim(&[VbaValue::Str("  x  ".into())]).unwrap(),
            VbaValue::Str("  x".into())
        );
    }

    // -------- Нови: Format --------
    #[test]
    fn format_decimal_places() {
        // НЕ `3.14159`: clippy `approx_constant` е deny и приема числа,
        // близки до PI, за грешка. `1.23456` тества същото (5 знака след
        // точката, закръгляне до 2).
        assert_eq!(
            bi_format(&[VbaValue::Float(1.23456), VbaValue::Str("0.00".into())]).unwrap(),
            VbaValue::Str("1.23".into())
        );
    }

    #[test]
    fn format_thousand_separator() {
        assert_eq!(
            bi_format(&[VbaValue::Int(1234567), VbaValue::Str("#,##0".into())]).unwrap(),
            VbaValue::Str("1,234,567".into())
        );
    }

    #[test]
    fn format_percent() {
        assert_eq!(
            bi_format(&[VbaValue::Float(0.125), VbaValue::Str("0.0%".into())]).unwrap(),
            VbaValue::Str("12.5%".into())
        );
    }
}

// ---------------------------------------------------------------------------
// Тест: всяко „stateful builtin" име трябва РЕАЛНО да работи
// ---------------------------------------------------------------------------
//
// **Защо е извън `mod tests`:** `mod tests` вътре в `builtins.rs` тества
// чистите функции. Този модул проверява ДОГОВОРА между `FILE_IO_NAMES` и
// `Interp::invoke` — затова ползва `Interp`.
#[cfg(test)]
mod stateful_builtin_tests {
    use crate::interp::Interp;
    use crate::value::VbaValue;

    /// Аргументи по функция (за да не падат на „липсва аргумент").
    fn args_for(name: &str) -> Vec<VbaValue> {
        match name {
            "eof" | "lof" | "loc" => vec![VbaValue::Int(99)],
            "dir" | "filelen" | "filecopy" | "kill" | "mkdir" | "rmdir" | "curdir" | "chdir"
            | "setattr" | "getattr" | "filedatetime" | "environ" | "shell" => {
                vec![VbaValue::Str("__nonexistent_probe__".into())]
            }
            "msgbox" | "inputbox" => vec![VbaValue::Str("probe".into())],
            _ => vec![],
        }
    }

    /// **Пази от точно този клас бъг:** име в `FILE_IO_NAMES` (значи
    /// `is_builtin()` го приема, линтерът го пропуска), но НЕ е имплементирано
    /// в `Interp::invoke` → потребителят получава Err 35 в runtime.
    ///
    /// Тестът вика всяко име и проверява, че грешката НЕ Е „неизвестна
    /// процедура". Другите грешки (Err 53 file not found, Err 52…) са ОК —
    /// значи функцията СЪЩЕСТВУВА.
    #[test]
    fn every_stateful_builtin_is_implemented() {
        let mut interp = Interp::new();
        interp.load("Sub Noop()\nEnd Sub\n").unwrap();

        let mut failures: Vec<String> = Vec::new();
        for name in crate::builtins::FILE_IO_NAMES {
            let args = args_for(name);
            if let Err(e) = interp.call(name, &args) {
                let msg = format!("{}", e);
                if msg.contains("unknown procedure") || msg.contains("Err#35") {
                    failures.push(format!("{} → {}", name, msg));
                }
            }
        }
        assert!(
            failures.is_empty(),
            "These functions are in FILE_IO_NAMES (the linter accepts them) but are NOT \
             имплементирани в Interp::invoke:\n  {}",
            failures.join("\n  ")
        );
    }

    /// `is_builtin` и `FILE_IO_NAMES` трябва да са в синхрон.
    #[test]
    fn is_builtin_reads_from_file_io_names() {
        for name in crate::builtins::FILE_IO_NAMES {
            assert!(
                crate::builtins::is_builtin(name),
                "`{}` is in FILE_IO_NAMES but is_builtin() denies it",
                name
            );
        }
    }

    /// Типовите суфикси работят и за stateful функции (`CurDir$`).
    #[test]
    fn type_suffix_works_for_stateful_names() {
        assert!(crate::builtins::is_builtin("CurDir$"));
        assert!(crate::builtins::is_builtin("Environ$"));
        assert!(crate::builtins::is_builtin("EOF%"));
    }

    /// `Environ("TEMP")` е пренасочен към пясъчника (защита).
    #[test]
    fn environ_temp_is_redirected_to_sandbox() {
        let mut interp = Interp::new();
        let sandbox = interp.files.sandbox().to_string_lossy().to_string();
        let v = interp
            .call("Environ", &[VbaValue::Str("TEMP".into())])
            .unwrap();
        assert_eq!(v.as_string(), sandbox, "TEMP must be the sandbox");
    }

    /// `Environ` на несъществуваща променлива → празен низ (не грешка).
    #[test]
    fn environ_unknown_var_is_empty_string() {
        let mut interp = Interp::new();
        let v = interp
            .call("Environ", &[VbaValue::Str("VBA_EMU_NO_SUCH_VAR_42".into())])
            .unwrap();
        assert_eq!(v.as_string(), "");
    }

    /// `CurDir()` връща пясъчника.
    #[test]
    fn curdir_returns_sandbox() {
        let mut interp = Interp::new();
        let sandbox = interp.files.sandbox().to_string_lossy().to_string();
        let v = interp.call("CurDir", &[]).unwrap();
        assert_eq!(v.as_string(), sandbox);
    }

    /// `Shell` не стартира процеси → връща 0.
    #[test]
    fn shell_is_noop_returning_zero() {
        let mut interp = Interp::new();
        let v = interp
            .call("Shell", &[VbaValue::Str("cmd.exe".into())])
            .unwrap();
        assert_eq!(v.as_int(), Some(0));
    }
}
