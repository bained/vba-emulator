//! Диагностика: какво реално има в `PROJECT` и `dir` stream за codepage.
//!
//! Употреба: cargo run --example codepage_probe -- <vbaProject.bin>

use vba_emulator::extract::cfb::CompoundFile;

fn main() {
    let path = std::env::args().nth(1).unwrap_or_else(|| {
        eprintln!("Usage: codepage_probe <vbaProject.bin>");
        std::process::exit(2);
    });
    let bytes = std::fs::read(&path).unwrap_or_else(|e| {
        eprintln!("cannot read {}: {}", path, e);
        std::process::exit(1);
    });
    let cfb = CompoundFile::open(bytes).unwrap_or_else(|e| {
        eprintln!("not a CFB: {}", e);
        std::process::exit(1);
    });

    println!("=== streams ===");
    for s in cfb.streams() {
        let len = cfb.read_stream(s).map(|b| b.len()).unwrap_or(0);
        println!("  {:28} {:8} B", s.name, len);
    }

    // --- PROJECT (plain text) ---
    if let Some(pe) = cfb.find_stream("PROJECT") {
        let data = cfb.read_stream(pe).unwrap_or_default();
        println!("\n=== PROJECT ({} B) - Codepage/LCID lines ===", data.len());
        for line in String::from_utf8_lossy(&data).lines() {
            let l = line.trim();
            if l.to_lowercase().contains("codepage")
                || l.to_lowercase().contains("lcid")
                || l.starts_with("ID=")
                || l.starts_with("Name=")
            {
                println!("  {:?}", l);
            }
        }
        // hexdump на първите 160 байта
        println!("\n  --- hexdump of PROJECT (first 160 B) ---");
        hexdump(&data[..data.len().min(160)]);
    } else {
        println!("\n!! no PROJECT stream");
    }

    // --- dir (binary, MS-OVBA §2.3.4.2) ---
    if let Some(de) = cfb.find_stream("dir") {
        let data = cfb.read_stream(de).unwrap_or_default();
        println!("\n=== dir ({} B) - header fields ===", data.len());
        // [MS-OVBA] §2.3.4.2 ProjectInformation:
        //   PROJECTSYSKIND   u32   @0        (0x0001 Win16 / 0x0002 Win32)
        //   PROJECTLCID      u32   @4
        //   PROJECTLCIDINVOKE u32  @8
        //   PROJECTCODEPAGE  u16   @12       ← ТОВА НИ ТРЯБВА
        //   PROJECTNAME      short-string @14 (len byte + N)
        // Проверка: PROJECTNAME трябва да е "VBAProject" (ASCII) — ако не е,
        // offset-ите са грешни и отчитаме това изрично.
        const OFF_CODEPAGE: usize = 12;
        if data.len() >= OFF_CODEPAGE + 2 {
            let syskind = u32::from_le_bytes([data[0], data[1], data[2], data[3]]);
            let lcid = u32::from_le_bytes([data[4], data[5], data[6], data[7]]);
            let lcid_inv = u32::from_le_bytes([data[8], data[9], data[10], data[11]]);
            let codepage = u16::from_le_bytes([data[OFF_CODEPAGE], data[OFF_CODEPAGE + 1]]);

            // Верификация: име на проекта на offset 14
            let name_len = data.get(14).copied().unwrap_or(0) as usize;
            let name_bytes = data.get(15..15 + name_len).unwrap_or(&[]);
            let name = String::from_utf8_lossy(name_bytes);

            println!(
                "  PROJECTSYSKIND    @0  = {:#010x} (1=Win16, 2=Win32)",
                syskind
            );
            println!(
                "  PROJECTLCID       @4  = {:#010x} (lang {:#x})",
                lcid,
                lcid & 0x3ff
            );
            println!("  PROJECTLCIDINVOKE @8  = {:#010x}", lcid_inv);
            println!("  PROJECTCODEPAGE   @12 = {:#06x} ({})", codepage, codepage);
            println!("  PROJECTNAME       @14 = {:?} (len={})", name, name_len);
            let ok = name.eq_ignore_ascii_case("VBAProject")
                || name.eq_ignore_ascii_case("VBAProject.".trim_end_matches('.'));
            println!(
                "  offsets look {}\n  -> codepage: {}",
                if ok {
                    "CORRECT"
                } else {
                    "WRONG (the name is not VBAProject!)"
                },
                guess_cp_name(codepage)
            );
        }
        println!("\n  --- hexdump of dir (first 96 B) ---");
        hexdump(&data[..data.len().min(96)]);
    } else {
        println!("\n!! no dir stream");
    }

    // --- PROJECTwm (UCS-2 module names) — показва реалните имена ---
    if let Some(pe) = cfb.find_stream("PROJECTwm") {
        let data = cfb.read_stream(pe).unwrap_or_default();
        println!("\n=== PROJECTwm ({} B) - UCS-2 names ===", data.len());
        hexdump(&data[..data.len().min(200)]);
        // декодирай като UTF-16LE след 0x00 разделител
        let mut out = String::new();
        let mut i = 0;
        while i + 1 < data.len() {
            let u = u16::from_le_bytes([data[i], data[i + 1]]);
            if u == 0 {
                if !out.is_empty() {
                    println!("  {:?}", out);
                    out.clear();
                }
            } else if u >= 0x20 && u != 0xFFFF {
                out.push(char::from_u32(u as u32).unwrap_or('.'));
            }
            i += 2;
        }
        if !out.is_empty() {
            println!("  {:?}", out);
        }
    }

    // --- Търси codepage навсякъде в dir (евристика) ---
    if let Some(de) = cfb.find_stream("dir") {
        let data = cfb.read_stream(de).unwrap_or_default();
        println!("\n=== dir: looking for codepage values in the first 64 B ===");
        let known = [
            874u16, 932, 936, 949, 950, 1250, 1251, 1252, 1253, 1254, 1255, 1256, 1257, 1258,
            10000, 65001,
        ];
        for off in 0..64usize.min(data.len().saturating_sub(1)) {
            let v = u16::from_le_bytes([data[off], data[off + 1]]);
            if known.contains(&v) {
                println!(
                    "  @{:#04x}: u16 = {} <- KNOWN codepage ({})",
                    off,
                    v,
                    guess_cp_name(v)
                );
            }
        }
        println!("\n=== PROJECT stream: full text (first 1200 B) ===");
        if let Some(pe) = cfb.find_stream("PROJECT") {
            let pdata = cfb.read_stream(pe).unwrap_or_default();
            for line in String::from_utf8_lossy(&pdata).lines().take(40) {
                println!("  {}", line);
            }
        }
    }

    println!("\n=== non-ASCII bytes in the modules (top 12) ===");
    let mut used_latin_cyr = [0usize; 256];
    for s in cfb.streams() {
        if s.name == "dir" || s.name == "PROJECT" || s.name == "_VBA_PROJECT" {
            continue;
        }
        let raw = cfb.read_stream(s).unwrap_or_default();
        // самото декомпресиране е в ole.rs; тук гледаме грубо компресираните
        for b in &raw {
            if *b >= 0x80 {
                used_latin_cyr[*b as usize] += 1;
            }
        }
    }
    let mut top: Vec<(usize, usize)> = (0x80..0x100).map(|b| (used_latin_cyr[b], b)).collect();
    top.sort_unstable_by(|a, b| b.0.cmp(&a.0));
    for (cnt, b) in top.iter().take(12) {
        if *cnt == 0 {
            break;
        }
        println!(
            "  {:#04x} ×{:6}   cp1251→'{}'   cp1252→'{}'",
            b,
            cnt,
            cp1251(*b as u8),
            cp1252(*b as u8)
        );
    }
}

fn guess_cp_name(cp: u16) -> &'static str {
    match cp {
        1250 => "CP1250 (Central Europe: Polish, Czech, Hungarian, Romanian)",
        1251 => "CP1251 (Cyrillic: Bulgarian, Russian, Ukrainian)",
        1252 => "CP1252 (Western Europe: German, French, Spanish)",
        1253 => "CP1253 (Greek)",
        1254 => "CP1254 (Turkish)",
        1255 => "CP1255 (Hebrew)",
        1256 => "CP1256 (Arabic)",
        1257 => "CP1257 (Baltic)",
        1258 => "CP1258 (Vietnamese)",
        874 => "CP874 (Thai)",
        932 => "CP932 (Japanese Shift-JIS)",
        936 => "CP936 (Chinese GBK)",
        949 => "CP949 (Korean)",
        950 => "CP950 (Chinese traditional)",
        65001 => "UTF-8",
        _ => "UNKNOWN",
    }
}

fn cp1251(b: u8) -> char {
    if (0xC0..=0xFF).contains(&b) {
        const U: &[char; 64] = &[
            'А', 'Б', 'В', 'Г', 'Д', 'Е', 'Ж', 'З', 'И', 'Й', 'К', 'Л', 'М', 'Н', 'О', 'П', 'Р',
            'С', 'Т', 'У', 'Ф', 'Х', 'Ц', 'Ч', 'Ш', 'Щ', 'Ъ', 'Ы', 'Ь', 'Э', 'Ю', 'Я', 'а', 'б',
            'в', 'г', 'д', 'е', 'ж', 'з', 'и', 'й', 'к', 'л', 'м', 'н', 'о', 'п', 'р', 'с', 'т',
            'у', 'ф', 'х', 'ц', 'ч', 'ш', 'щ', 'ъ', 'ы', 'ь', 'э', 'ю', 'я',
        ];
        U[(b - 0xC0) as usize]
    } else {
        '.'
    }
}

fn cp1252(b: u8) -> char {
    const T: [char; 32] = [
        '€', '.', '‚', 'ƒ', '„', '…', '†', '‡', 'ˆ', '‰', 'Š', '‹', 'Œ', '.', 'Ž', '.', '.', '‘',
        '’', '“', '”', '•', '–', '—', '˜', '™', 'š', '›', 'œ', '.', 'ž', 'Ÿ',
    ];
    if (0x80..=0x9F).contains(&b) {
        T[(b - 0x80) as usize]
    } else {
        b as char
    }
}

fn hexdump(data: &[u8]) {
    for (i, chunk) in data.chunks(16).enumerate() {
        print!("  {:04x}  ", i * 16);
        for b in chunk {
            print!("{:02x} ", b);
        }
        for _ in chunk.len()..16 {
            print!("   ");
        }
        print!(" |");
        for b in chunk {
            let c = *b as char;
            print!(
                "{}",
                if c.is_ascii_graphic() || c == ' ' {
                    c
                } else {
                    '.'
                }
            );
        }
        println!("|");
    }
}
