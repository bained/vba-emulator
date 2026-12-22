//! Високо ниво: extract VBA модули от `vbaProject.bin`.
//!
//! Използва [`cfb`] за да намери streams, [`compress`] за декомпресия и
//! `PROJECT` stream за kind hints (`Module=` / `Class=` / `BaseClass=`).
//!
//! Заобикаля `dir` stream parser-a (който е много капризен и версийно-зависим),
//! разчитайки на факта, че **CFB stream names СА имената на модулите**.

use std::collections::HashMap;

use crate::error::VbaResult;
use crate::extract::cfb::CompoundFile;
use crate::extract::compress::decompress_vba;
use crate::extract::dir_stream::ModuleKind;

#[derive(Debug, Clone)]
pub struct ExtractedModule {
    pub name: String,
    pub kind: ModuleKind,
    pub source: String,
    /// true ако decompressor-ът е успял; иначе source е празен/частичен
    pub decompressed_ok: bool,
    /// размерът на компресирания поток (за диагностика)
    pub raw_size: usize,
}

/// Извлича всички VBA модули от `vbaProject.bin`.
pub fn extract_modules(bytes: &[u8]) -> VbaResult<Vec<ExtractedModule>> {
    let cfb = CompoundFile::open(bytes.to_vec())?;

    // 1) Kind hints от PROJECT stream (plain text)
    let project_kinds = if let Some(pe) = cfb.find_stream("PROJECT") {
        let data = cfb.read_stream(pe).unwrap_or_default();
        parse_project_stream(&data)
    } else {
        HashMap::new()
    };

    // 1b) Кодек на проекта — ЗАДЪЛЖИТЕЛНО преди декодиране на source-а.
    //     Без него не-ASCII текст (кирилица/немски/…) излиза грешен.
    let codepage = read_codepage(&cfb);

    // 2) Обхождаме всички streams
    let mut result = Vec::new();
    for stream in cfb.streams() {
        let name = stream.name.clone();
        if is_internal(&name) {
            continue;
        }
        let raw = match cfb.read_stream(stream) {
            Ok(b) => b,
            Err(_) => continue,
        };
        // Module Stream = [PerformanceCache] + CompressedContainer. Реалният
        // container не винаги е в началото (има PerformanceCache префикс).
        //
        // Избираме кандидата с **най-висок скор за качество** (виж
        // `vba_score`), а не най-дългия изход: при `frmAddTask` offset 4356
        // дава 35 байта боклук + целия source (3029 B), а offset 4397 —
        // чист source (2994 B). Дължината предпочиташе боклука.
        let mut decompressed: Option<Vec<u8>> = None;
        let mut best: i64 = i64::MIN;
        for start in container_candidates(&raw) {
            if let Ok(out) = decompress_vba(&raw[start..]) {
                if let Some(score) = vba_score(&out) {
                    if score > best {
                        best = score;
                        decompressed = Some(out);
                    }
                }
            }
        }
        let Some(body) = decompressed else {
            // Не е VBA compressed container (Table/ListObject streams и т.н.)
            continue;
        };
        let decompressed_ok = true;
        let source = decode_text(&body, codepage);

        let kind = project_kinds
            .get(&name)
            .copied()
            .unwrap_or_else(|| guess_kind(&name));

        result.push(ExtractedModule {
            name,
            kind,
            source,
            decompressed_ok,
            raw_size: raw.len(),
        });
    }
    Ok(result)
}
/// Намира началото на `CompressedContainer` в Module Stream.
///
/// Module Stream може да има `PerformanceCache` префикс преди реалните
/// компресирани данни, затова търсим байт `0x01`, след който chunk-веригата
/// изчерпва остатъка от stream-а (или почти целия — понякога има trailer).
///
/// **Защо не просто `data[0] == 0x01`:** в реални файлове (проверено с
/// (реален корпоративен `.xlsm`) stream-ът започва с `01 16 03 00 ...`,
/// където `PerformanceCache` данните случайно започват с 0x01 и тогава
/// първите 4 байта се тълкуват като безсмислен header → грешни токени.
/// Кандидати за начало на `CompressedContainer`, подредени по приоритет.
///
/// 1. offset 0 (ако започва с валидна chunk верига);
/// 2. offsets, където веригата изчерпва ТОЧНО остатъка (по-дългите първи);
/// 3. останалите offsets с `0x01` и поне един валиден chunk.
fn container_candidates(data: &[u8]) -> Vec<usize> {
    let mut out: Vec<usize> = Vec::new();
    if data.len() < 3 {
        return out;
    }
    // offset 0 с приоритет, ако веригата е валидна
    if data[0] == 0x01 && container_walk(data).is_some() {
        out.push(0);
    }
    // Само offsets с ВАЛИДНА chunk верига — иначе се хващат случайни 0x01
    // във вече декомпресираните данни (регресия: 18 модула вместо 38).
    let mut found: Vec<(usize, usize)> = Vec::new();
    let mut i = 1usize;
    while i + 3 <= data.len() {
        if data[i] == 0x01 {
            if let Some(len) = container_walk(&data[i..]) {
                found.push((i, len));
            }
        }
        i += 1;
    }
    // точно изчерпващите stream-а първи (най-дългите), после останалите
    let mut exact: Vec<(usize, usize)> = found
        .iter()
        .copied()
        .filter(|(off, len)| off + len == data.len())
        .collect();
    exact.sort_by_key(|&(off, _)| std::cmp::Reverse(off));
    for (off, _) in exact {
        if !out.contains(&off) {
            out.push(off);
        }
    }
    let mut rest: Vec<(usize, usize)> = found
        .into_iter()
        .filter(|(off, _)| !out.contains(off))
        .collect();
    rest.sort_by_key(|&(_, len)| std::cmp::Reverse(len));
    for (off, _) in rest {
        if !out.contains(&off) {
            out.push(off);
        }
    }
    out
}

/// Обхожда chunk-ове; връща дължината на валидната верига (или None).
fn container_walk(data: &[u8]) -> Option<usize> {
    let mut pos = 1usize; // signature
    let mut chunks = 0usize;
    while pos + 2 <= data.len() {
        let header = u16::from_le_bytes([data[pos], data[pos + 1]]);
        let size = ((header & 0x0FFF) as usize) + 3;
        if size < 3 || pos + size > data.len() {
            break;
        }
        pos += size;
        chunks += 1;
    }
    if chunks > 0 {
        Some(pos)
    } else {
        None
    }
}

fn is_internal(name: &str) -> bool {
    matches!(
        name,
        "dir" | "PROJECT" | "PROJECTwm" | "PROJECTlk" | "_VBA_PROJECT"
    ) || name.starts_with("__SRP_")
        || name == "f"
        || name == "o"
        || name.starts_with('\u{1}')
        || name.starts_with('\u{3}')
}

fn guess_kind(name: &str) -> ModuleKind {
    let l = name.to_lowercase();
    if l.starts_with("cls") {
        ModuleKind::Class
    } else if l.starts_with("frm") || l.starts_with("form") {
        ModuleKind::Form
    } else if l.starts_with("mod") || l == "moduleadmin" || l == "qsortjaggedarr" {
        ModuleKind::Standard
    } else if l.starts_with("sheet") || l == "thisworkbook" {
        ModuleKind::Document
    } else {
        ModuleKind::Unknown
    }
}

fn parse_project_stream(data: &[u8]) -> HashMap<String, ModuleKind> {
    let text = String::from_utf8_lossy(data);
    let mut m = HashMap::new();
    for line in text.lines() {
        let t = line.trim();
        if let Some(eq) = t.find('=') {
            let key = &t[..eq];
            let val = t[eq + 1..].trim();

            let kind = match key {
                "Module" => Some(ModuleKind::Standard),
                "Class" => Some(ModuleKind::Class),
                "BaseClass" | "Document" => Some(ModuleKind::Document),
                _ => None,
            };
            if let Some(k) = kind {
                m.insert(val.to_string(), k);
            }
        }
    }
    m
}

/// Извлича `PROJECTCODEPAGE` от `dir` stream-а.
///
/// **⚠️ Offset 0x22 (34), НЕ 12!** Измерено на реален `.xlsm`: `PROJECTNAME`
/// идва в **UCS-2** представяне (не ANSI), затова заглавната част е по-дълга
/// от описаната в [MS-OVBA] §2.3.4.2.
/// Затова търсим стойност, която е **познат Windows codepage**, в прозореца
/// 0x10..0x40 — устойчиво и на двете подредби.
fn read_codepage(cfb: &CompoundFile) -> Option<u16> {
    let de = cfb.find_stream("dir")?;
    let dir = cfb.read_stream(de).ok()?;
    const KNOWN: &[u16] = &[
        1250, 1251, 1252, 1253, 1254, 1255, 1256, 1257, 1258, 874, 932, 936, 949, 950, 65001,
        10000, 20866, 28591,
    ];
    for off in 0x10..0x40.min(dir.len().saturating_sub(1)) {
        let v = u16::from_le_bytes([dir[off], dir[off + 1]]);
        if KNOWN.contains(&v) {
            return Some(v);
        }
    }
    // Индийските codepage-ове (57002..57011) са високи — отделно, за да не ги
    // объркаме с произволно u16 в заглавната част.
    for off in 0x10..0x40.min(dir.len().saturating_sub(1)) {
        let v = u16::from_le_bytes([dir[off], dir[off + 1]]);
        if (57002..=57011).contains(&v) {
            return Some(v);
        }
    }
    None
}

/// Декодира VBA source от `vbaProject.bin` с правилния кодек.
///
/// **Правилата (в ред):**
/// 1. Валиден UTF-8 → това е UTF-8 (съвременни редактори, `.bas` файлове).
/// 2. `PROJECTCODEPAGE` → съответния `Codec` (CP1251, CP1252, …).
/// 3. Непознат кодек (CJK/multibyte) → **lossy UTF-8** с видимо
///    предупреждение. НИКОГА тиха CP1251 подмяна — тя дава активни
///    грешни резултати (`0xE4` = `ф` вместо `ä`).
fn decode_text(bytes: &[u8], codepage: Option<u16>) -> String {
    // 1) UTF-8 (най-честият случай за файлове/тестове)
    if let Ok(s) = std::str::from_utf8(bytes) {
        return s.to_string();
    }
    // 2) Табличен кодек
    if let Some(cp) = codepage {
        if let Some(codec) = crate::extract::codepage::by_id(cp) {
            return codec.decode(bytes);
        }
        // 3) Непознат кодек — lossy, но ВИДИМО
        eprintln!(
            "vbaProject.bin: codepage {} is not supported - decoding with UTF-8 lossy \
             (не-ASCII знаци може да са неточни)",
            crate::extract::codepage::name_of(cp)
        );
        return String::from_utf8_lossy(bytes).to_string();
    }
    // Няма codepage → lossy (безопасно, без да твърдим че е CP1251)
    String::from_utf8_lossy(bytes).to_string()
}

/// Скор за качество на декомпресиран output (по-висок = по-чист VBA).
///
/// `None` означава „не е VBA" (твърде много NUL/контролни знаци).
///
/// Защо не просто дължина: при грешен container offset изходът може да
/// започва с няколко байта боклук и после да съдържа целия source — тогава
/// „най-дълъг" избира боклука (точно това се случи с `frmAddTask`).
/// Затова: награда за печатни знаци и за `Attribute VB_Name` в **началото**,
/// наказание за контролни знаци.
pub(crate) fn vba_score(bytes: &[u8]) -> Option<i64> {
    if bytes.is_empty() {
        return None;
    }
    let head = &bytes[..bytes.len().min(8192)];
    let text = String::from_utf8_lossy(head);

    // Боклук: много NUL или контролни символи — но гледаме само първите
    // 200 знака, за да не отхвърлим валиден source заради контролни байтове,
    // останали в края на декомпресията.
    let mut control = 0i64;
    let mut good = 0i64;
    for ch in text.chars() {
        if ch == '\0' {
            control += 3; // NUL е много силен сигнал за боклук
        } else if ch.is_control() && ch != '\r' && ch != '\n' && ch != '\t' {
            control += 1;
        } else if ch.is_alphanumeric() || ch == ' ' || ch == '_' {
            good += 1;
        }
    }
    let head_good: i64 = text
        .chars()
        .take(200)
        .filter(|c| c.is_alphanumeric() || *c == ' ' || *c == '_' || *c == '\n')
        .count() as i64;
    if control > 0 && control * 10 > good && head_good < 40 {
        return None;
    }

    let mut score = good - control * 20;

    // VBA source винаги започва с `Attribute VB_Name` (или `Option`), но при
    // грешен container offset преди него може да има няколко контролни байта
    // (дори в същия „ред"). Затова гледаме първите ~120 смислени знака:
    // ако там има `Attribute VB_Name`/`Option ` — това е source-ът, а
    // префиксът е боклук, който вече е наказан в `control`.
    let head_meaningful: String = text
        .chars()
        .filter(|c| !c.is_control() || *c == ' ' || *c == '\t')
        .take(120)
        .collect();
    let head_trimmed = head_meaningful.trim_start();
    if head_trimmed.starts_with("Attribute VB_Name") || head_trimmed.starts_with("Option ") {
        score += 100_000;
    } else if !text.chars().any(|c| c.is_alphanumeric()) {
        return None; // няма смислен текст → не е VBA
    }
    if text.contains("Attribute VB_Name") {
        score += 1_000;
    }
    Some(score)
}

/// Изходът прилича ли на VBA source?
///
/// Обвивка около [`vba_score`] — пази старото поведение за тестове.
#[cfg_attr(not(test), allow(dead_code))]
pub(crate) fn looks_like_vba(bytes: &[u8]) -> bool {
    if vba_score(bytes).is_none() {
        return false;
    }
    let head = &bytes[..bytes.len().min(8192)];
    let text = String::from_utf8_lossy(head);
    text.contains("Attribute VB_Name")
        || text.contains("Option Explicit")
        || text.contains("Sub ")
        || text.contains("Function ")
        || text.contains("Property ")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn score_prefers_pristine_source_over_garbage_prefixed() {
        // Синтетичен случай (името е неутрално — НЕ от реален проект):
        // префикс с контролни (не NUL) байтове + source срещу чист source.
        // Чистият трябва да бие, защото започва с `Attribute VB_Name`;
        // префиксът дава наказание, но не е боклук.
        let mut garbage_then_source: Vec<u8> = Vec::new();
        garbage_then_source.extend(std::iter::repeat_n(0x11u8, 6));
        garbage_then_source
            .extend_from_slice(b"Attribute VB_Name = \"modSample\"\nPrivate Sub X()\nEnd Sub\n");
        let pristine: Vec<u8> =
            b"Attribute VB_Name = \"modSample\"\nPrivate Sub X()\nEnd Sub\n".to_vec();

        let a = vba_score(&garbage_then_source).expect("the garbage prefix must not be None");
        let b = vba_score(&pristine).expect("pristine must not be None");
        assert!(
            b > a,
            "clean source must beat garbage: pristine={} garbage={}",
            b,
            a
        );
        // Изцяло NUL → None (защита срещу неправилен container)
        assert!(vba_score(&[0u8; 32]).is_none());
        // Много NUL дори при малко четим текст → None
        let mut mostly_nul = vec![0u8; 40];
        mostly_nul.extend_from_slice(b"ab");
        assert!(vba_score(&mostly_nul).is_none());
    }

    #[test]
    fn score_rejects_nul_heavy_output() {
        let mut junk = vec![0u8; 400];
        junk.extend_from_slice(b"abc");
        assert!(vba_score(&junk).is_none());
    }

    #[test]
    fn score_accepts_plain_vba_without_attribute() {
        // Module stream винаги има Attribute, но parser-ски вход може без.
        let src = b"Option Explicit\nSub Main()\n    Debug.Print 1\nEnd Sub\n";
        assert!(vba_score(src).is_some());
        assert!(vba_score(src).unwrap() > 0);
    }

    #[test]
    fn score_is_none_for_empty() {
        assert!(vba_score(&[]).is_none());
    }

    #[test]
    fn looks_like_vba_recognises_procedures() {
        assert!(looks_like_vba(
            b"Private Sub Foo()\n    MsgBox \"hi\"\nEnd Sub\n"
        ));
        assert!(looks_like_vba(b"Attribute VB_Name = \"x\"\n"));
        assert!(!looks_like_vba(&[0u8; 500]));
    }

    #[test]
    fn score_prefers_longer_valid_source() {
        // Два чисти VBA изхода — по-дългият печели (повече букви).
        let short = b"Attribute VB_Name = \"a\"\n";
        let long: Vec<u8> = std::iter::repeat(&b"Attribute VB_Name = \"a\"\n"[..])
            .take(20)
            .flatten()
            .copied()
            .collect();
        assert!(vba_score(&long) > vba_score(short));
    }
}
