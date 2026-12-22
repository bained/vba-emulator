//! Лексер за VBA.
//!
//! Изходът е `Vec<Token>`, всеки с позиция (ред, колона) за добри грешки.
//!
//! Дизайн за разширяемост:
//! - Ключовите думи са в `Keyword` enum + `KEYWORDS` таблица. Добавяш нова
//!   ключова дума с **два реда** (enum вариант + запис в таблицата).
//! - Простите оператори са в `Op` enum + `OP_TOKENS` таблица.

use crate::error::{VbaError, VbaResult};

#[derive(Debug, Clone, PartialEq)]
pub enum Token {
    Keyword(Keyword),
    Ident(String),
    Int(i64),
    Float(f64),
    Str(String),
    /// Дата-литерал `#2024-01-15#` → OLE serial (както `VbaValue::Date`).
    DateLit(f64),
    Op(Op),
    Newline,
    Eof,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Keyword {
    Sub,
    Function,
    End,
    Dim,
    As,
    If,
    Then,
    Else,
    ElseIf,
    For,
    To,
    Step,
    Next,
    Do,
    Loop,
    While,
    Wend,
    Until,
    Select,
    Case,
    Exit,
    Print,
    Debug,
    Let,
    Set,
    Call,
    And,
    Or,
    Not,
    Xor,
    Mod,
    True,
    False,
    Nothing,
    Empty,
    Null,
    Is,
    /// `x Like "a*"` — wildcard сравнение (не е `Option Compare`-зависимо).
    Like,
    ByVal,
    ByRef,
    Optional,
    // VBA class / access modifiers
    Public,
    Private,
    Property,
    Get,
    New,
    Me,
    Attribute,
    Option,
    Explicit,
    Version,
    Class,
    Begin,
    Static,
    Assert,
    // Type / Enum declarations
    Type,
    Enum,
    // With ... End With
    With,
    // Arrays
    ReDim,
    Preserve,
    Each,
    Erase,
    In,
    // Constants
    Const,
    // Error handling
    On,
    Error,
    Resume,
    GoTo,
    // --- Файлов I/O (VBA ядро, не COM) ---
    /// `Open path For Input/Output/Append/Binary As #n`
    Open,
    /// `Close #n` / `Close` (всички)
    Close,
    /// `Print #n, ...` / `Write #n, ...`
    Write,
    /// `Input #n, ...` / `Open ... For Input`
    Input,
    /// `Get #n, pos, var` (binary read)
    GetFile,
    /// `Put #n, pos, var` (binary write)
    PutFile,
    /// `Seek #n, pos` / `Seek(n)`
    Seek,
    /// `Lock #n` / `Unlock #n`
    Lock,
    Unlock,
    /// `Open ... For Binary As #n`
    Binary,
    /// `Open ... For Append` / `Append` в други контексти
    Append,
    /// `ParamArray args() As Variant` — variadic параметър
    ParamArray,
}

/// Пълната таблица. Ключът е **lowercase** (VBA не е case-sensitive).
pub const KEYWORDS: &[(&str, Keyword)] = &[
    // --- Файлов I/O (VBA ядро, не COM) ---
    // `Open`/`Close`/`Write`/`Input`/`Seek`/`Lock`/`Unlock`/`Binary`/`Append`
    // ВНИМАНИЕ: `Get`/`Put` са заети от `Property Get` — затова НЕ са тук.
    // `Get #n` / `Put #n` се разпознават в parser-а по контекст (след тях има `#`).
    ("open", Keyword::Open),
    ("close", Keyword::Close),
    ("write", Keyword::Write),
    ("input", Keyword::Input),
    ("seek", Keyword::Seek),
    ("lock", Keyword::Lock),
    ("unlock", Keyword::Unlock),
    ("binary", Keyword::Binary),
    ("append", Keyword::Append),
    ("paramarray", Keyword::ParamArray),
    ("sub", Keyword::Sub),
    ("function", Keyword::Function),
    ("end", Keyword::End),
    ("dim", Keyword::Dim),
    ("as", Keyword::As),
    ("if", Keyword::If),
    ("then", Keyword::Then),
    ("else", Keyword::Else),
    ("elseif", Keyword::ElseIf),
    ("for", Keyword::For),
    ("to", Keyword::To),
    ("step", Keyword::Step),
    ("next", Keyword::Next),
    ("do", Keyword::Do),
    ("loop", Keyword::Loop),
    ("while", Keyword::While),
    ("wend", Keyword::Wend),
    ("until", Keyword::Until),
    ("select", Keyword::Select),
    ("case", Keyword::Case),
    ("exit", Keyword::Exit),
    ("print", Keyword::Print),
    ("debug", Keyword::Debug),
    ("let", Keyword::Let),
    ("set", Keyword::Set),
    ("call", Keyword::Call),
    ("and", Keyword::And),
    ("or", Keyword::Or),
    ("not", Keyword::Not),
    ("xor", Keyword::Xor),
    ("mod", Keyword::Mod),
    ("true", Keyword::True),
    ("false", Keyword::False),
    ("nothing", Keyword::Nothing),
    ("empty", Keyword::Empty),
    ("null", Keyword::Null),
    ("is", Keyword::Is),
    ("like", Keyword::Like),
    ("byval", Keyword::ByVal),
    ("byref", Keyword::ByRef),
    ("optional", Keyword::Optional),
    ("public", Keyword::Public),
    ("private", Keyword::Private),
    ("property", Keyword::Property),
    ("get", Keyword::Get),
    ("new", Keyword::New),
    ("me", Keyword::Me),
    ("attribute", Keyword::Attribute),
    ("option", Keyword::Option),
    ("explicit", Keyword::Explicit),
    ("version", Keyword::Version),
    ("class", Keyword::Class),
    ("begin", Keyword::Begin),
    ("static", Keyword::Static),
    ("assert", Keyword::Assert),
    ("type", Keyword::Type),
    ("enum", Keyword::Enum),
    ("with", Keyword::With),
    ("redim", Keyword::ReDim),
    ("preserve", Keyword::Preserve),
    ("each", Keyword::Each),
    ("erase", Keyword::Erase),
    ("in", Keyword::In),
    ("const", Keyword::Const),
    ("on", Keyword::On),
    ("error", Keyword::Error),
    ("resume", Keyword::Resume),
    ("goto", Keyword::GoTo),
];

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Op {
    Plus,
    Minus,
    Star,
    Slash,
    Backslash,
    Caret,
    Amp,
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
    LParen,
    RParen,
    Comma,
    Dot,
    Colon,
    Semi,
    /// `[` — bracket нотация (`[A1]` ≡ `Range("A1")`), `[vbNewLine]`
    LBracket,
    /// `]`
    RBracket,
    /// `$` — в адреси (`[A$1]`, `#` и др.); тук е рядко, но да не гърми лексерът.
    Dollar,
    /// `:=` — named argument (`Find(What:="*")`).
    ColonEq,
    /// `#` — file number (`Print #f, x`, `Open ... As #f`, `Close #f`).
    /// (Дата-литералите `#1/15/2024#` са отделен `Token::DateLit`.)
    Hash,
}

pub const OP_TOKENS: &[(&str, Op)] = &[
    ("+", Op::Plus),
    ("-", Op::Minus),
    ("*", Op::Star),
    ("/", Op::Slash),
    ("\\", Op::Backslash),
    ("^", Op::Caret),
    ("&", Op::Amp),
    ("=", Op::Eq),
    ("<>", Op::Ne),
    ("<=", Op::Le),
    (">=", Op::Ge),
    ("<", Op::Lt),
    (">", Op::Gt),
    ("(", Op::LParen),
    (")", Op::RParen),
    (",", Op::Comma),
    (".", Op::Dot),
    (":", Op::Colon),
    (";", Op::Semi),
    ("[", Op::LBracket),
    ("]", Op::RBracket),
    ("$", Op::Dollar),
    ("#", Op::Hash),
    // Двусимволен, затова трябва да е ПРЕДИ ":" в таблицата — lexer-ът
    // проверява двусимволна съвкупност първа, но за сигурност го държим тук.
    (":=", Op::ColonEq),
];

/// Лексира целия source.
pub fn tokenize(src: &str) -> VbaResult<Vec<Token>> {
    let bytes: Vec<char> = src.chars().collect();
    let mut i = 0usize;
    let mut line = 1usize;
    let mut col = 1usize;
    let mut out: Vec<Token> = Vec::new();

    while i < bytes.len() {
        let c = bytes[i];

        // Нова линия
        if c == '\r' {
            i += 1;
            continue;
        }
        if c == '\n' {
            out.push(Token::Newline);
            i += 1;
            line += 1;
            col = 1;
            continue;
        }
        // Whitespace
        if c == ' ' || c == '\t' {
            i += 1;
            col += 1;
            continue;
        }
        // Коментар до края на реда. VBA позволява продължение на реда и СЛЕД
        // коментар (`' виж по-долу _` + нов ред). Тогава:
        //   * ако и следващият ред е коментар — той е част от същия коментар;
        //   * ако е КОД — той Е код, НО ако е „продължение на мъртъв statement“
        //     (израз, започващ със стринг/оператор/`,`), това е грешка в кода
        //     (напр. коментиран многоредов SQL с `_` и оставени редове).
        if c == '\'' {
            loop {
                while i < bytes.len() && bytes[i] != '\n' {
                    i += 1;
                }
                // `_` (последен смислен знак преди края на реда)?
                let mut k = i;
                while k > 0 && matches!(bytes[k - 1], ' ' | '\t' | '\r') {
                    k -= 1;
                }
                let cont = k > 0 && bytes[k - 1] == '_';
                if !cont || i >= bytes.len() {
                    break;
                }
                // Следващият не-празен знак
                let mut j = i + 1;
                while j < bytes.len() && matches!(bytes[j], ' ' | '\t' | '\r') {
                    j += 1;
                }
                if j >= bytes.len() {
                    break;
                }
                let next = bytes[j];
                let next_is_comment = next == '\'';
                // Край на жив statement? → следващият ред е НОВ statement.
                let next_ends_stmt = next == '\n'
                    || (j + 1 < bytes.len() && bytes[j] == '\r' && bytes[j + 1] == '\n');
                // „Мъртъв“ statement (коментиран преди `_`): израз, който не
                // може да започне statement — стринг, оператор, `,`, `)`, `]`.
                let next_is_broken_expr = !matches!(
                    next,
                    'A'..='Z' | 'a'..='z' | '_' | '\'' | '\n' | '\r'
                );
                if next_ends_stmt {
                    break; // реален нов ред — не пипаме
                }
                if !next_is_comment && !next_is_broken_expr {
                    // Следва РЕАЛЕН код (`If …`, `x = 1`) — не поглъщаме.
                    break;
                }
                // Иначе: следва коментар ИЛИ остатък от коментиран statement —
                // и той е част от коментара.
                i += 1; // '\n'
                line += 1;
                col = 1;
            }
            continue;
        }
        // Line-continuation `_` в края на реда
        if c == '_' && (i + 1 >= bytes.len() || bytes[i + 1] == '\r' || bytes[i + 1] == '\n') {
            i += 1;
            if i < bytes.len() && bytes[i] == '\r' {
                i += 1;
            }
            if i < bytes.len() && bytes[i] == '\n' {
                i += 1;
                line += 1;
                col = 1;
            }
            continue;
        }
        // Стринг "..."
        if c == '"' {
            let (tok, ni, ncol) = lex_string(&bytes, i, line, col)?;
            out.push(tok);
            i = ni;
            col = ncol;
            continue;
        }
        // Дата-литерал `#1/15/2024#` / `#2024-01-15 10:30:00#` — VBA го дава
        // като `VbaValue::Date`.
        //
        // ВАЖНО: `#` има ДВЕ значения в VBA:
        //   1. дата-литерал: `#1/15/2024#`
        //   2. file number:  `Open ... As #f` / `Print #f, x` / `Close #f`
        //
        // Различаваме ги по съдържанието: дата-литералът ВИНАГИ съдържа
        // поне една цифра. `#f` / `#1` без затварящ `#` е file number.
        // `#` е и суфикс за Double (`x#`), но той е част от идентификатор
        // (виж по-горе) и не стига до тук.
        if c == '#' {
            let start = i + 1;
            let mut j = start;
            while j < bytes.len() && bytes[j] != '#' && bytes[j] != '\n' {
                j += 1;
            }
            let closed = j < bytes.len() && bytes[j] == '#';
            if closed {
                let raw: String = bytes[start..j].iter().collect();
                let has_digit = raw.chars().any(|ch| ch.is_ascii_digit());
                // Дата трябва да съдържа цифра И да се парсне.
                if has_digit {
                    if let Some(serial) = crate::date::parse_date_str(&raw) {
                        out.push(Token::DateLit(serial));
                        col += j - i + 1;
                        i = j + 1;
                        continue;
                    }
                }
            }
            // Не е дата → `#` е оператор за file number (`Print #f`, `Close #f`).
            out.push(Token::Op(Op::Hash));
            i += 1;
            col += 1;
            continue;
        }
        // Число
        // ВАЖНО: `&H`/`&O` са **литерали** (`&HD8F0D8`, `&O17`), НЕ конкатенация!
        // Трябва да е преди `OP_TOKENS` (`&` → `Op(Amp)`), защото иначе
        // `&HD8F0D8` се разпада на `Amp` + `Ident("HD8F0D8")`.
        //
        // VBA: `&H7FFFFFFF` = 2147483647 (Long), `&HFFFFFFFF` = **-1** (Long е
        // 32-битов и се интерпретира като допълнение на две). Проверено срещу
        // реален Excel (`ProbeHex.bas`). Затова маскираме до 32 бита.
        //
        // `&O` (октал) липсваше до 1.0.1 и се парсваше като конкатенация —
        // виж `docs/ai/_BUGS.md` BUG 7.
        if c == '&' && i + 2 < bytes.len() {
            let tag = bytes[i + 1];
            let (radix, follows) = if tag == 'H' || tag == 'h' {
                (16u32, bytes[i + 2].is_ascii_hexdigit())
            } else if tag == 'O' || tag == 'o' {
                (8u32, ('0'..='7').contains(&bytes[i + 2]))
            } else {
                (0, false)
            };
            if follows {
                let mut j = i + 2;
                while j < bytes.len()
                    && if radix == 16 {
                        bytes[j].is_ascii_hexdigit()
                    } else {
                        ('0'..='7').contains(&bytes[j])
                    }
                {
                    j += 1;
                }
                let raw: String = bytes[i + 2..j].iter().collect();
                let value = u64::from_str_radix(&raw, radix).map_err(|_| {
                    VbaError::lexer(
                        line,
                        col,
                        format!("invalid radix-{} literal: {}", radix, raw),
                    )
                })?;
                // `&H`/`&O` са 32-битов Long. Затова маскираме и знаково разширяваме.
                let long = (value & 0xFFFF_FFFF) as u32 as i32 as i64;
                out.push(Token::Int(long));
                i = j;
                col += raw.len() + 2;
                continue;
            }
        }
        if c.is_ascii_digit() || (c == '.' && i + 1 < bytes.len() && bytes[i + 1].is_ascii_digit())
        {
            let (tok, ni, ncol) = lex_number(&bytes, i, col)?;
            out.push(tok);
            i = ni;
            col = ncol;
            continue;
        }
        // Идентификатор/ключова дума
        if c.is_alphabetic() || c == '_' {
            let start = i;
            while i < bytes.len() && (bytes[i].is_alphanumeric() || bytes[i] == '_') {
                i += 1;
            }
            // Suffix за тип на декларацията: `Mid$`, `x%`, `n&`, `d#`, `f!`,
            // `CVar@`. Той е част от името, но САМО когато след него не идва
            // друг идентификатор/число (иначе `x & y` е конкатенация).
            if i < bytes.len() && matches!(bytes[i], '$' | '%' | '&' | '@' | '!' | '#') {
                let next = bytes.get(i + 1).copied();
                let glues = match next {
                    None => true,
                    Some(ch) => !(ch.is_alphanumeric() || ch == '_'),
                };
                // `&` след интервал е конкатенация: `x & y` → НЕ лепим.
                let is_amp = bytes[i] == '&';
                let preceded_by_space = i > start && bytes[i - 1] == ' ';
                if glues && !(is_amp && preceded_by_space) {
                    i += 1;
                }
            }
            let word: String = bytes[start..i].iter().collect();
            col += word.chars().count();
            let lower = word.to_lowercase();
            if let Some((_, kw)) = KEYWORDS.iter().find(|(k, _)| *k == lower) {
                out.push(Token::Keyword(*kw));
            } else {
                out.push(Token::Ident(word));
            }
            continue;
        }
        // Оператор (двусимволен пръв)
        let two: String = bytes[i..std::cmp::min(i + 2, bytes.len())].iter().collect();
        if let Some((_, op)) = OP_TOKENS.iter().find(|(s, _)| *s == two) {
            out.push(Token::Op(*op));
            i += 2;
            col += 2;
            continue;
        }
        let one: String = std::iter::once(bytes[i]).collect();
        if let Some((_, op)) = OP_TOKENS.iter().find(|(s, _)| *s == one) {
            out.push(Token::Op(*op));
            i += 1;
            col += 1;
            continue;
        }
        return Err(VbaError::lexer(
            line,
            col,
            format!("unknown character: {:?}", c),
        ));
    }
    out.push(Token::Eof);
    Ok(out)
}

fn lex_string(
    chars: &[char],
    mut i: usize,
    line: usize,
    col: usize,
) -> VbaResult<(Token, usize, usize)> {
    let mut result = String::new();
    i += 1;
    let mut ccol = col + 1;
    loop {
        if i >= chars.len() {
            return Err(VbaError::lexer(line, col, "unterminated string"));
        }
        let c = chars[i];
        if c == '"' {
            if i + 1 < chars.len() && chars[i + 1] == '"' {
                result.push('"');
                i += 2;
                ccol += 2;
                continue;
            }
            i += 1;
            ccol += 1;
            return Ok((Token::Str(result), i, ccol));
        }
        result.push(c);
        i += 1;
        ccol += 1;
    }
}

fn lex_number(chars: &[char], mut i: usize, col: usize) -> VbaResult<(Token, usize, usize)> {
    let start = i;
    while i < chars.len() && chars[i].is_ascii_digit() {
        i += 1;
    }
    let mut is_float = false;
    if i + 1 < chars.len() && chars[i] == '.' && chars[i + 1].is_ascii_digit() {
        is_float = true;
        i += 1;
        while i < chars.len() && chars[i].is_ascii_digit() {
            i += 1;
        }
    }
    // Scientific notation: `1E+20`, `1.5e-3`, `2E5`.
    //
    // Липсваше до 1.0.1: `1E+20` се парсваше като `1` + `E` + `+20` и гърмеше.
    // Реален код го ползва (`1E+20` е идиоматично за Double). Виж
    // `docs/ai/_FIXED.md` BUG 18.
    if i < chars.len() && (chars[i] == 'E' || chars[i] == 'e') {
        let mut j = i + 1;
        // Необязателен знак.
        if j < chars.len() && (chars[j] == '+' || chars[j] == '-') {
            j += 1;
        }
        // Трябва да има поне една цифра след експонентата, иначе `E` е
        // идентификатор/продължение на израз, не експонента.
        if j < chars.len() && chars[j].is_ascii_digit() {
            is_float = true;
            i = j;
            while i < chars.len() && chars[i].is_ascii_digit() {
                i += 1;
            }
        }
    }
    let s: String = chars[start..i].iter().collect();
    // Суфикс за ТИП на литерала: `100#` (Double), `5!` (Single), `7@` (Currency),
    // `5&` (Long). Стойността не се променя — суфиксът само задава типа.
    //
    // Реален код (modApp.bas:550):
    //     If Len(fractionText) = 2 Then amount = amount + CDbl(CLng(fractionText)) / 100#
    if i < chars.len() && matches!(chars[i], '#' | '!' | '@') {
        is_float = true;
        i += 1;
    } else if i < chars.len() && chars[i] == '&' {
        // `5&` — Long. Опасност няма: `x & y` стига тук само ако преди `&`
        // има число в СЪЩИЯ токен (`5 & y` има интервал → отделен `Op(Amp)`).
        i += 1;
    }
    let tok = if is_float {
        Token::Float(
            s.parse()
                .map_err(|_| VbaError::lexer(0, col, format!("invalid number {}", s)))?,
        )
    } else {
        // Цяло число, но само ако се побира в i64. `1E+20` (scientific, но
        // is_float вече го хваща) и `999999999999999999999` не се побират —
        // тогава е Float. Иначе `as i64` satur-ва и дава i64::MAX тихо.
        match s.parse::<i64>() {
            Ok(v) => Token::Int(v),
            Err(_) => Token::Float(
                s.parse()
                    .map_err(|_| VbaError::lexer(0, col, format!("invalid number {}", s)))?,
            ),
        }
    };
    Ok((tok, i, col + (i - start)))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn type_suffix_glued_to_name() {
        // `Mid$(...)` — суфиксът е част от името на функцията.
        let ts = tokenize("x = Mid$(\"ab\", 1, 1)").unwrap();
        assert!(
            matches!(&ts[2], Token::Ident(s) if s == "Mid$"),
            "{:?}",
            ts[2]
        );
    }

    #[test]
    fn ampersand_after_space_is_concat_not_suffix() {
        // `x & y` — конкатенация, НЕ суфикс `x&`.
        let ts = tokenize("z = x & y").unwrap();
        assert!(matches!(&ts[2], Token::Ident(s) if s == "x"), "{:?}", ts[2]);
        assert!(matches!(&ts[3], Token::Op(Op::Amp)), "{:?}", ts[3]);
        assert!(matches!(&ts[4], Token::Ident(s) if s == "y"), "{:?}", ts[4]);
    }

    #[test]
    fn ampersand_as_declaration_suffix() {
        // `Dim n&` — суфиксът е част от името (Leibherr: `Dim LastRow&`).
        let ts = tokenize("n& = 5").unwrap();
        assert!(
            matches!(&ts[0], Token::Ident(s) if s == "n&"),
            "{:?}",
            ts[0]
        );
    }

    #[test]
    fn comment_continuation_only_swallows_comments() {
        // `' ... _` + ред-коментар → и двата реда са коментар.
        let ts = tokenize("' a _\n' b\nx = 1").unwrap();
        assert!(
            ts.iter().any(|t| matches!(t, Token::Ident(s) if s == "x")),
            "{:?}",
            ts
        );
        // `' ... _` + реален код (`If …`) → кодът НЕ се поглъща (frmEditMeasurements).
        let ts2 = tokenize("' a _\nIf x Then\nEnd If").unwrap();
        assert!(
            ts2.iter().any(|t| matches!(t, Token::Keyword(Keyword::If))),
            "{:?}",
            ts2
        );
        // `' ... _` + остатък от коментиран SQL (стринг) → второто Е коментар
        // (clsWrkld 456: commented multi-line statement with `_`).
        let ts3 = tokenize("' sql = db.aColumn(\"SELECT\" & _\n    \"[week]=\" & x)").unwrap();
        assert!(
            !ts3.iter().any(|t| matches!(t, Token::Str(_))),
            "the string must be part of the comment: {:?}",
            ts3
        );
    }

    #[test]
    fn tokenize_simple_sub() {
        let src = "Sub Hello()\n  Debug.Print \"hi\"\nEnd Sub\n";
        let ts = tokenize(src).unwrap();
        assert!(matches!(ts[0], Token::Keyword(Keyword::Sub)));
        assert!(matches!(&ts[1], Token::Ident(s) if s == "Hello"));
    }

    #[test]
    fn comment_ignored() {
        let ts = tokenize("' just a comment\nx").unwrap();
        assert!(matches!(ts[0], Token::Newline));
        assert!(matches!(&ts[1], Token::Ident(s) if s == "x"));
    }

    #[test]
    fn two_char_op() {
        let ts = tokenize("a <> b").unwrap();
        assert!(ts.iter().any(|t| matches!(t, Token::Op(Op::Ne))));
    }

    #[test]
    fn string_with_escaped_quote() {
        let ts = tokenize("\"say \"\"hi\"\"\"").unwrap();
        if let Token::Str(s) = &ts[0] {
            assert_eq!(s, "say \"hi\"");
        } else {
            panic!("expected Str");
        }
    }
}
