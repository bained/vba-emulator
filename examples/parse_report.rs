//! Анализ: пуска всеки извлечен модул през парсера на емулатора и групира
//! грешките по вид. **Само отчет — нищо не променя.**
//!
//! Употреба: cargo run --example parse_report -- <dir с .bas/.cls/.frm>

use std::collections::BTreeMap;
use std::path::PathBuf;

fn main() {
    let dir = std::env::args().nth(1).unwrap_or_else(|| {
        eprintln!("Usage: parse_report <dir>");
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

    // (нормализирано съобщение) -> (брой, файлове)
    let mut groups: BTreeMap<String, (usize, Vec<String>)> = BTreeMap::new();
    let mut ok = 0usize;
    let mut failed = 0usize;

    println!(
        "{:28} {:6} {:8} {}",
        "file", "lines", "status", "first error"
    );
    println!("{}", "-".repeat(100));

    for path in &files {
        let name = path
            .file_name()
            .and_then(|s| s.to_str())
            .unwrap_or("?")
            .to_string();
        let src = match std::fs::read_to_string(path) {
            Ok(s) => s,
            Err(e) => {
                println!("{:28} {:>6} ERROR  {}", name, 0, e);
                continue;
            }
        };
        let lines = src.lines().count();
        let res = vba_emulator::parser::parse(&src);
        match res {
            Ok(_) => {
                ok += 1;
                println!("{:28} {:>6} OK", name, lines);
            }
            Err(e) => {
                failed += 1;
                let msg = e.to_string();
                let key = normalize(&msg);
                let entry = groups.entry(key.clone()).or_insert((0, Vec::new()));
                entry.0 += 1;
                if !entry.1.contains(&name) {
                    entry.1.push(name.clone());
                }
                // Точен ред/колона: `e` носи ред/колона, но ако са 0 — търсим
                // в съобщението `(pos N)` и го превеждаме през tokens.
                let loc = locate(&src, &msg, &e);
                let one_line = msg.lines().next().unwrap_or("").to_string();
                println!("{:28} {:>6} FAIL  {}  {}", name, lines, loc, one_line);
            }
        }
    }

    println!("\n== SUMMARY ==");
    println!("{} files: {} OK, {} FAIL", files.len(), ok, failed);

    println!("\n== ERROR GROUPS (by frequency) ==");
    let mut list: Vec<(String, usize, Vec<String>)> = groups
        .into_iter()
        .map(|(k, (n, files))| (k, n, files))
        .collect();
    list.sort_by(|a, b| b.1.cmp(&a.1).then(a.0.cmp(&b.0)));
    for (i, (key, n, files_of)) in list.iter().enumerate() {
        println!("\n[{}] x{} — {}", i + 1, n, key);
        println!("    files: {}", files_of.join(", "));
    }
}

/// Връща `"ред:токен"` за грешката.
///
/// ВАЖНО (бъг, поправен 2026-12-21): по-рано тук се брояха `Token::Newline`
/// само за токените **преди** `pos`, но `pos` е 0-базиран индекс на токена,
/// който Е сгрешил — значи `Newline`-ите трябва да се броят **включително**.
/// Освен това старият код четеше `(pos N)` от текста на съобщението, което
/// даваше безсмислени редове като `2769` за 597-редов файл. Сега ползваме
/// `VbaError::token` (индекс на токена), който е истинският източник.
fn locate(src: &str, _msg: &str, err: &vba_emulator::error::VbaError) -> String {
    // 1) Ако парсерът е задал реда директно — вярваме му.
    if err.line > 0 {
        return format!("{:>5}", err.line);
    }
    // 2) Индекс на токена (0-базиран) → ред чрез броене на Newline.
    if let Some(pos) = err.token {
        if let Ok(tokens) = vba_emulator::lexer::tokenize(src) {
            // Броим Newline (вкл. токена на индекса pos — той е „текущият“).
            let line = 1 + tokens
                .iter()
                .take((pos + 1).min(tokens.len()))
                .filter(|t| matches!(t, vba_emulator::lexer::Token::Newline))
                .count();
            return format!("{:>5}:{:>5}", line, pos);
        }
    }
    "  ?  ".to_string()
}

/// Маха конкретните идентификатори/номера, за да групираме сходни грешки:
/// `'Foo'` → `'<ID>'`, числа → `<N>`.
fn normalize(msg: &str) -> String {
    let first = msg.lines().next().unwrap_or(msg);
    let mut out = String::new();
    let mut chars = first.chars().peekable();
    while let Some(c) = chars.next() {
        if c == '\'' {
            // копирай докрая на кавичката като <ID>
            let mut buf = String::new();
            for d in chars.by_ref() {
                if d == '\'' {
                    break;
                }
                buf.push(d);
            }
            if buf.is_empty() {
                out.push('\'');
            } else {
                out.push_str("<ID>");
            }
        } else if c.is_ascii_digit() {
            while matches!(chars.peek(), Some(d) if d.is_ascii_digit()) {
                chars.next();
            }
            out.push_str("<N>");
        } else {
            out.push(c);
        }
    }
    out.trim().to_string()
}
