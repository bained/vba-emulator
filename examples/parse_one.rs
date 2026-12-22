//! Парсва ЕДИН файл и при грешка показва точния ред с контекст.
//!
//! Употреба: cargo run --example parse_one -- <file.bas>
//!
//! Редът се взима от `VbaError::token` (0-базиран индекс на токен) — виж
//! коментара в `parse_report::locate` за поправения off-by-one бъг.

fn main() {
    let path = std::env::args().nth(1).unwrap_or_else(|| {
        eprintln!("Usage: parse_one <file>");
        std::process::exit(2);
    });
    let src = match std::fs::read_to_string(&path) {
        Ok(s) => s,
        Err(e) => {
            eprintln!("cannot read {}: {}", path, e);
            std::process::exit(1);
        }
    };

    match vba_emulator::parser::parse(&src) {
        Ok(m) => println!(
            "OK: {} procedures, {} module decls",
            m.procedures.len(),
            m.decls.len()
        ),
        Err(e) => {
            println!("FAIL: {}", e);
            let pos = e.token;
            let tokens = vba_emulator::lexer::tokenize(&src).unwrap_or_default();
            // Ред 1-базиран: брой Newline **включително** токена на индекса.
            let line = if e.line > 0 {
                e.line
            } else if let Some(p) = pos {
                1 + tokens
                    .iter()
                    .take((p + 1).min(tokens.len()))
                    .filter(|t| matches!(t, vba_emulator::lexer::Token::Newline))
                    .count()
            } else {
                0
            };

            if let Some(pos) = pos {
                println!("\n--- context around line {} (token {}) ---", line, pos);
                for (i, text) in src.lines().enumerate() {
                    let n = i + 1;
                    if n + 3 >= line && n <= line + 3 {
                        println!(
                            "{}{:>5}: {}",
                            if n == line { ">> " } else { "   " },
                            n,
                            text
                        );
                    }
                }
                let from = pos.saturating_sub(12);
                let to = (pos + 12).min(tokens.len());
                println!("\n--- tokens {}..{} ---", from, to);
                for (i, t) in tokens.iter().enumerate().take(to).skip(from) {
                    println!("{}{:>5}: {:?}", if i == pos { ">> " } else { "   " }, i, t);
                }
            } else {
                println!("(no token position in the error)");
            }
            std::process::exit(1);
        }
    }
}
