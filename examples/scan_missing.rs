//! Скенер: намира **всички** липсващи в нашия парсер VBA конструкции
//! в извлечените модули (без да спира на първата грешка).
//!
//! Употреба: cargo run --example scan_missing -- <dir>

use std::collections::BTreeMap;
use std::path::PathBuf;

/// (име на конструкта, пример, функция „този ред съдържа ли го")
type Rule = (&'static str, &'static str, fn(&str) -> bool);

/// Маха стрингове и коментари, за да не дава фалшиви положителни.
fn strip_strings_and_comments(line: &str) -> String {
    let mut out = String::new();
    let mut in_str = false;
    let mut chars = line.chars().peekable();
    while let Some(c) = chars.next() {
        if in_str {
            if c == '"' {
                if chars.peek() == Some(&'"') {
                    chars.next(); // escaped ""
                } else {
                    in_str = false;
                }
            }
            out.push(' ');
            continue;
        }
        if c == '"' {
            in_str = true;
            out.push(' ');
            continue;
        }
        if c == '\'' {
            break; // коментар до края
        }
        out.push(c);
    }
    out
}

fn has_code(line: &str, needle: &str) -> bool {
    strip_strings_and_comments(line).contains(needle)
}

fn is_decl_line(line: &str) -> bool {
    let t = strip_strings_and_comments(line).trim_start().to_lowercase();
    t.starts_with("dim ")
        || t.starts_with("const ")
        || t.starts_with("static ")
        || t.starts_with("public ")
        || t.starts_with("private ")
}

fn contains_cell_brackets(line: &str) -> bool {
    let c = strip_strings_and_comments(line);
    let mut chars = c.chars().peekable();
    while let Some(ch) = chars.next() {
        if ch != '[' {
            continue;
        }
        let mut inner = String::new();
        for d in chars.by_ref() {
            if d == ']' {
                break;
            }
            inner.push(d);
        }
        let t = inner.trim();
        let looks_like_cell = !t.is_empty()
            && t.chars()
                .all(|x| x.is_alphanumeric() || x == ':' || x == '$');
        if looks_like_cell {
            return true;
        }
    }
    false
}

fn returned_object_call(line: &str) -> bool {
    let c = strip_strings_and_comments(line);
    if let Some(i) = c.find(")(") {
        return i > 0 && c[..i].contains('(');
    }
    false
}

const RULES: &[Rule] = &[
    (
        "Decl \":\" (colon after a declaration)",
        "Dim x As Long: x = 1",
        |l| is_decl_line(l) && strip_strings_and_comments(l).contains(':'),
    ),
    (
        "named args `:=`",
        "Find(What:=\"*\", LookIn:=xlValues)",
        |l| has_code(l, ":="),
    ),
    (
        "`Is` operator in an expression",
        "If Not ws Is Nothing Then",
        |l| {
            let low = strip_strings_and_comments(l).to_lowercase();
            low.contains(" is nothing") || low.contains(" is not ")
        },
    ),
    ("`Const` declaration", "Const HEADER_ROW As Long = 1", |l| {
        let t = strip_strings_and_comments(l).trim_start().to_lowercase();
        t.starts_with("const ") || t.starts_with("public const ") || t.starts_with("private const ")
    }),
    (
        "`[A1]` bracket notation",
        "[A1].Activate",
        contains_cell_brackets,
    ),
    (
        "`As New` in Dim/Public/Private",
        "Public db As New clsDB",
        |l| {
            let low = strip_strings_and_comments(l).to_lowercase();
            is_decl_line(l) && low.contains(" as new ")
        },
    ),
    (
        "call on a returned object `Foo(...)(i)`",
        "fnIsoFirstDayAndWeekNr(sYear)(1)",
        returned_object_call,
    ),
    ("`Case 1, 3 To 5` (mixed list)", "Case 1, 3 To 5", |l| {
        let t = strip_strings_and_comments(l).trim_start().to_lowercase();
        t.starts_with("case ") && t.contains(',') && t.contains(" to ")
    }),
    (
        "`Private Type` / `Public Type` (UDT)",
        "Private Type Point",
        |l| {
            let t = strip_strings_and_comments(l).trim_start().to_lowercase();
            t.starts_with("private type ") || t.starts_with("public type ")
        },
    ),
    ("`GoSub` / `Return`", "GoSub label", |l| {
        let t = strip_strings_and_comments(l).trim_start().to_lowercase();
        t.starts_with("gosub ") || t == "return"
    }),
    (
        "`Optional` parameter",
        "Optional status As String = \"\"",
        |l| {
            strip_strings_and_comments(l)
                .to_lowercase()
                .contains("optional ")
        },
    ),
    (
        "`With` on an expression, not just a name",
        "With ws.Range(\"A2:A\" & lastRow)",
        |l| {
            let c = strip_strings_and_comments(l);
            let t = c.trim_start().to_lowercase();
            match t.strip_prefix("with ") {
                Some(rest) => {
                    let body = rest.trim();
                    body.contains('(') || body.contains('.')
                }
                None => false,
            }
        },
    ),
    ("`Attribute` directives", "Attribute VB_Base = ...", |l| {
        let t = strip_strings_and_comments(l).trim_start().to_lowercase();
        t.starts_with("attribute ")
    }),
    (
        "`Property Get` with parameters",
        "Property Get usrTasks(usrId As Long, ...)",
        |l| {
            let t = strip_strings_and_comments(l).to_lowercase();
            t.trim_start().starts_with("property get ") && t.contains('(')
        },
    ),
    (
        "`Module.Method` as a statement (`Me.foo`)",
        "Me.Init 1",
        |l| {
            let t = strip_strings_and_comments(l).trim_start().to_lowercase();
            t.starts_with("me.")
        },
    ),
];

/// Excel enum константи (`xl*`) и VBA константи (`vb*`) — трябват като
/// предварително дефинирани идентификатори, иначе стават неразпознати.
const ENUM_NAMES: &[&str] = &[
    "xlByRows",
    "xlByColumns",
    "xlUp",
    "xlDown",
    "xlToLeft",
    "xlToRight",
    "xlPrevious",
    "xlNext",
    "xlValues",
    "xlFormulas",
    "xlPart",
    "xlWhole",
    "xlDelimited",
    "xlCellTypeVisible",
    "xlCellTypeAllFormatConditions",
    "xlSheetHidden",
    "xlSheetVisible",
    "xlSheetVeryHidden",
    "xlNone",
    "xlLeft",
    "xlRight",
    "xlCenter",
    "xlTop",
    "xlBottom",
    "vbCritical",
    "vbInformation",
    "vbExclamation",
    "vbQuestion",
    "vbNewLine",
    "vbCrLf",
    "vbTab",
    "vbYesNo",
    "vbOKOnly",
    "vbNullString",
    "vbBinaryCompare",
    "vbTextCompare",
];

fn main() {
    let dir = std::env::args().nth(1).unwrap_or_else(|| {
        eprintln!("Usage: scan_missing <dir>");
        std::process::exit(2);
    });

    let mut files: Vec<PathBuf> = match std::fs::read_dir(&dir) {
        Ok(rd) => rd
            .filter_map(|e| e.ok())
            .map(|e| e.path())
            .filter(|p| {
                matches!(
                    p.extension().and_then(|s| s.to_str()),
                    Some("bas") | Some("cls") | Some("frm")
                )
            })
            .collect(),
        Err(e) => {
            eprintln!("cannot read {}: {}", dir, e);
            std::process::exit(1);
        }
    };
    files.sort();

    // конструкт -> (брой редове, файлове, примери)
    let mut hits: BTreeMap<&'static str, (usize, Vec<String>, Vec<String>)> = BTreeMap::new();
    // enum име -> (брой, файлове)
    let mut enums: BTreeMap<&'static str, (usize, Vec<String>)> = BTreeMap::new();

    for path in &files {
        let stem = path
            .file_stem()
            .and_then(|s| s.to_str())
            .unwrap_or("?")
            .to_string();
        let src = match std::fs::read_to_string(path) {
            Ok(s) => s,
            Err(_) => continue,
        };
        for (lineno, line) in src.lines().enumerate() {
            for (rule_name, _example, f) in RULES {
                if f(line) {
                    let e = hits.entry(rule_name).or_insert((0, Vec::new(), Vec::new()));
                    e.0 += 1;
                    if !e.1.contains(&stem) {
                        e.1.push(stem.clone());
                    }
                    if e.2.len() < 3 {
                        e.2.push(format!("{}:{}: {}", stem, lineno + 1, line.trim()));
                    }
                }
            }
            for en in ENUM_NAMES {
                if line.contains(en) {
                    let e = enums.entry(en).or_insert((0, Vec::new()));
                    e.0 += 1;
                    if !e.1.contains(&stem) {
                        e.1.push(stem.clone());
                    }
                }
            }
        }
    }

    println!("== MISSING CONSTRUCTS (by occurrence count) ==\n");
    let mut list: Vec<(&'static str, usize, Vec<String>, Vec<String>)> = hits
        .into_iter()
        .map(|(k, (n, f, ex))| (k, n, f, ex))
        .filter(|(_, n, _, _)| *n > 0)
        .collect();
    list.sort_by(|a, b| b.1.cmp(&a.1));

    for (name, n, files_of, examples) in &list {
        let example = RULES
            .iter()
            .find(|(k, _, _)| k == name)
            .map(|(_, d, _)| *d)
            .unwrap_or("");
        println!("### {} - {} lines in {} files", name, n, files_of.len());
        println!("    example: {}", example);
        for ex in examples {
            println!("    seen in: {}", ex);
        }
        if files_of.len() <= 6 {
            println!("    files: {}", files_of.join(", "));
        }
        println!();
    }

    println!("== IDENTIFIERS that must be defined (xl*/vb*) ==\n");
    let mut exl: Vec<(&'static str, usize, Vec<String>)> =
        enums.into_iter().map(|(k, (n, f))| (k, n, f)).collect();
    exl.sort_by(|a, b| b.1.cmp(&a.1));
    for (k, n, files_of) in exl {
        println!("{:<26} {:>4} lines in {} files", k, n, files_of.len());
    }
}
