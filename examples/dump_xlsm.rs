//! Диагностика: извлича VBA модули от реален `.xlsm` и показва статистика.
//!
//! Употреба: cargo run --example inspect_xlsm -- "<път/до/file.xlsm>"

fn main() {
    let args: Vec<String> = std::env::args().skip(1).collect();
    let Some(path) = args.first() else {
        eprintln!("Usage: inspect_xlsm <file.xlsm> [--dump <module>]");
        std::process::exit(2);
    };

    let data = match std::fs::read(path) {
        Ok(d) => d,
        Err(e) => {
            eprintln!("cannot read {}: {}", path, e);
            std::process::exit(1);
        }
    };

    // .xlsm е ZIP → вземаме vbaProject.bin
    let zip = match vba_emulator::excel::zip::ZipArchive::new(&data) {
        Ok(z) => z,
        Err(e) => {
            eprintln!("not a ZIP: {}", e);
            std::process::exit(1);
        }
    };
    println!("ZIP entries: {}", zip.names().len());

    let vba = match zip.read("xl/vbaProject.bin") {
        Ok(b) => b,
        Err(e) => {
            eprintln!("missing xl/vbaProject.bin: {}", e);
            std::process::exit(1);
        }
    };
    println!("vbaProject.bin: {} bytes", vba.len());

    // Диагностика: къде в stream-а започва валиден CompressedContainer?
    if let Ok(cfb) = vba_emulator::extract::cfb::CompoundFile::open(vba.clone()) {
        if let Some(s) = cfb.streams().first() {
            if let Ok(d) = cfb.read_stream(s) {
                println!("  stream '{}' len={}", s.name, d.len());
                let hex: Vec<String> = d.iter().take(64).map(|b| format!("{:02x}", b)).collect();
                println!("  hex[0..64]: {}", hex.join(" "));
                let mut found = None;
                for i in 0..d.len().saturating_sub(3) {
                    if d[i] == 0x01 && walk_chunks(&d[i..]) == Some(d.len() - i) {
                        found = Some(i);
                        break;
                    }
                }
                match found {
                    Some(i) => println!("  VALID container at offset {}", i),
                    None => println!("  NO valid container found in the stream"),
                }
            }
        }
    }

    let modules = match vba_emulator::extract::extract_modules(&vba) {
        Ok(m) => m,
        Err(e) => {
            eprintln!("extract_modules failed: {}", e);
            std::process::exit(1);
        }
    };

    println!("\n=== {} modules ===", modules.len());
    let mut ok = 0;
    let mut bad = 0;
    let mut total_lines = 0usize;
    for m in &modules {
        let lines = m.source.lines().count();
        total_lines += lines;
        if m.decompressed_ok && !m.source.trim().is_empty() {
            ok += 1;
        } else {
            bad += 1;
        }
        println!(
            "{:<28} {:<10} {:>6} B -> {:>5} lines {}",
            m.name,
            format!("{:?}", m.kind),
            m.raw_size,
            lines,
            if m.decompressed_ok && !m.source.trim().is_empty() {
                "OK"
            } else {
                "??"
            }
        );
    }
    println!(
        "\nSummary: {} OK, {} without source, {} lines total",
        ok, bad, total_lines
    );

    // --diagnose <module>
    if let Some(pos) = args.iter().position(|a| a == "--diagnose") {
        if let Some(name) = args.get(pos + 1) {
            diagnose(&vba, name);
        }
    }

    // --extract-all <dir>
    if let Some(pos) = args.iter().position(|a| a == "--extract-all") {
        if let Some(dir) = args.get(pos + 1) {
            extract_all(&modules, dir);
        } else {
            eprintln!("--extract-all requires a directory");
        }
    }

    // --dump <module>
    if let Some(pos) = args.iter().position(|a| a == "--dump") {
        if let Some(name) = args.get(pos + 1) {
            if let Some(m) = modules.iter().find(|m| m.name.eq_ignore_ascii_case(name)) {
                println!("\n=== {} ({:?}) ===", m.name, m.kind);
                println!("{}", m.source);
            } else {
                eprintln!("no module '{}'", name);
            }
        }
    }
}

/// Диагностика на конкретен Module Stream: показва hex на първите байтове,
/// всички кандидат-offset-и и началото на декомпресирания изход за всеки.
fn diagnose(vba: &[u8], name: &str) {
    use vba_emulator::extract::cfb::CompoundFile;

    let cfb = match CompoundFile::open(vba.to_vec()) {
        Ok(c) => c,
        Err(e) => {
            eprintln!("CFB: {}", e);
            return;
        }
    };
    let entry = match cfb.find_stream(name) {
        Some(e) => e,
        None => {
            eprintln!("no stream '{}'", name);
            return;
        }
    };
    let raw = match cfb.read_stream(entry) {
        Ok(b) => b,
        Err(e) => {
            eprintln!("read_stream: {}", e);
            return;
        }
    };
    println!("=== diagnose '{}' ({} bytes) ===", name, raw.len());
    let hex: Vec<String> = raw.iter().take(48).map(|b| format!("{:02x}", b)).collect();
    println!("hex[0..48]: {}", hex.join(" "));

    let mut shown = 0;
    for i in 0..raw.len().saturating_sub(3) {
        if raw[i] != 0x01 {
            continue;
        }
        if walk_chunks(&raw[i..]).is_none() {
            continue;
        }
        let out = match vba_emulator::extract::compress::decompress_vba(&raw[i..]) {
            Ok(o) => o,
            Err(_) => continue,
        };
        if out.is_empty() {
            continue;
        }
        let preview: String = String::from_utf8_lossy(&out[..out.len().min(120)])
            .chars()
            .map(|c| if c.is_control() && c != '\n' { '.' } else { c })
            .collect();
        println!("  offset {:>6} → {:>6} B out | {:?}", i, out.len(), preview);
        shown += 1;
        if shown >= 12 {
            println!("  ... (more candidates)");
            break;
        }
    }
}

/// Записва всички модули като отделни файлове в `dir`.
/// Разширение: `.cls` за Class, `.frm` за Form, `.bas` иначе.
fn extract_all(modules: &[vba_emulator::extract::ExtractedModule], dir: &str) {
    use vba_emulator::extract::ModuleKind;

    if let Err(e) = std::fs::create_dir_all(dir) {
        eprintln!("cannot create {}: {}", dir, e);
        return;
    }

    let mut written = 0usize;
    let mut skipped = 0usize;
    for m in modules {
        if !m.decompressed_ok || m.source.trim().is_empty() {
            skipped += 1;
            continue;
        }
        let ext = match m.kind {
            ModuleKind::Class => "cls",
            ModuleKind::Form => "frm",
            _ => "bas",
        };
        let safe: String = m
            .name
            .chars()
            .map(|c| {
                if c.is_alphanumeric() || c == '_' {
                    c
                } else {
                    '_'
                }
            })
            .collect();
        let path = format!("{}/{}.{}", dir.trim_end_matches('/'), safe, ext);

        // Class модулите: source-ът вече съдържа `VERSION 1.0 CLASS` /
        // `Attribute VB_Name`. За да се парсват еднакво, оставяме го както е —
        // parser-ът разпознава `.cls` header-а по `Attribute VB_Name`.
        let mut body = m.source.clone();
        if !body.ends_with('\n') {
            body.push('\n');
        }

        match std::fs::write(&path, body) {
            Ok(_) => {
                written += 1;
                println!("written: {}", path);
            }
            Err(e) => eprintln!("error writing {}: {}", path, e),
        }
    }
    println!(
        "\n--extract-all: {} files written to {}, {} skipped (no source)",
        written, dir, skipped
    );
}

/// Обхожда chunk-ове от `data` (започвайки със signature) и връща дължината,
/// ако това е валиден CompressedContainer, който точно изчерпва `data`.
fn walk_chunks(data: &[u8]) -> Option<usize> {
    let mut pos = 1usize; // signature
    let mut chunks = 0usize;
    while pos + 2 <= data.len() {
        let header = u16::from_le_bytes([data[pos], data[pos + 1]]);
        let size = ((header & 0x0FFF) as usize) + 3;
        if size < 3 || pos + size > data.len() {
            return None;
        }
        pos += size;
        chunks += 1;
    }
    if chunks > 0 && pos == data.len() {
        Some(pos)
    } else {
        None
    }
}
