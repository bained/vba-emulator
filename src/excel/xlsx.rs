//! Четене на `.xlsx` → [`Workbook`].
//!
//! Не ползваме XML crate: за XLSX ни трябват само няколко прости неща —
//! атрибути на `<c r="A1" t="s">`, съдържание на `<v>`/`<t>`/`<f>`, и
//! `name="..."` от `<sheet>`. Затова имаме малък tag scanner по-долу.
//!
//! Поддържани типове клетки (`t`):
//! - `s` — споделен низ (индекс в `sharedStrings`);
//! - `str` — формулен текст;
//! - `b` — boolean (`1`/`0`);
//! - `e` — грешка (`#N/A` и т.н.);
//! - без `t` или `n` — число.

use crate::error::{VbaError, VbaResult};
use crate::value::VbaValue;

use super::model::{Cell, Workbook, Worksheet};
use super::zip::ZipArchive;

/// Чете `.xlsx` от байтове.
pub fn read_xlsx(data: &[u8]) -> VbaResult<Workbook> {
    let zip = ZipArchive::new(data)?;

    let shared = read_shared_strings(&zip)?;
    let sheet_rels = read_sheet_rels(&zip)?;
    let sheet_names = read_sheet_names(&zip)?;

    if sheet_names.is_empty() {
        return Err(VbaError::runtime(
            "XLSX: no sheets found in xl/workbook.xml",
        ));
    }

    let mut workbook = Workbook::default();
    for (idx, (name, rid)) in sheet_names.iter().enumerate() {
        let target = sheet_rels
            .iter()
            .find(|(r, _)| r.eq_ignore_ascii_case(rid))
            .map(|(_, t)| t.clone())
            .unwrap_or_else(|| format!("worksheets/sheet{}.xml", idx + 1));
        let path = resolve_xl_path(&target);
        let mut ws = Worksheet::new(name);
        if let Ok(xml) = zip.read(&path) {
            parse_sheet(&xml, &shared, &mut ws)?;
        }
        workbook.sheets.push(ws);
    }
    Ok(workbook)
}

/// `worksheets/sheet1.xml` → `xl/worksheets/sheet1.xml`;
/// `/xl/worksheets/sheet1.xml` → `xl/worksheets/sheet1.xml`.
///
/// (Ключовете в ZIP архива включват `xl/` префикса.)
fn resolve_xl_path(target: &str) -> String {
    let t = target.trim_start_matches('/');
    if t.starts_with("xl/") {
        t.to_string()
    } else {
        format!("xl/{}", t)
    }
}

// ---------------------------------------------------------------------------
// sharedStrings.xml / workbook.xml
// ---------------------------------------------------------------------------

fn read_shared_strings(zip: &ZipArchive) -> VbaResult<Vec<String>> {
    let xml = match zip.read("xl/sharedStrings.xml") {
        Ok(x) => x,
        Err(_) => return Ok(Vec::new()),
    };
    let text = String::from_utf8_lossy(&xml);
    let mut out = Vec::new();
    for si in find_blocks(&text, "si") {
        let mut s = String::new();
        for t in find_elements(&si, "t") {
            s.push_str(&decode_xml_entities(&t));
        }
        out.push(s);
    }
    Ok(out)
}

fn read_sheet_names(zip: &ZipArchive) -> VbaResult<Vec<(String, String)>> {
    let xml = zip.read("xl/workbook.xml")?;
    let text = String::from_utf8_lossy(&xml);
    let mut out = Vec::new();
    for tag in find_all_tags(&text, "sheet") {
        let name = attr(&tag, "name").unwrap_or_default();
        let rid = attr_suffix(&tag, ":id").unwrap_or_default();
        out.push((decode_xml_entities(&name), rid));
    }
    Ok(out)
}

fn read_sheet_rels(zip: &ZipArchive) -> VbaResult<Vec<(String, String)>> {
    let xml = match zip.read("xl/_rels/workbook.xml.rels") {
        Ok(x) => x,
        Err(_) => return Ok(Vec::new()),
    };
    let text = String::from_utf8_lossy(&xml);
    let mut out = Vec::new();
    for tag in find_all_tags(&text, "Relationship") {
        if let (Some(id), Some(target)) = (attr(&tag, "Id"), attr(&tag, "Target")) {
            out.push((id, target));
        }
    }
    Ok(out)
}

// ---------------------------------------------------------------------------
// sheetN.xml: клетки
// ---------------------------------------------------------------------------

fn parse_sheet(xml: &[u8], shared: &[String], ws: &mut Worksheet) -> VbaResult<()> {
    let text = String::from_utf8_lossy(xml);

    for (open_tag, body) in find_blocks_with_tag(&text, "c") {
        let addr = match attr(&open_tag, "r") {
            Some(a) => a,
            None => continue,
        };
        let t = attr(&open_tag, "t").unwrap_or_default();

        let v_text = find_elements(&body, "v")
            .into_iter()
            .next()
            .map(|v| decode_xml_entities(&v))
            .unwrap_or_default();
        let is_formula = body.contains("<f");

        let value = match t.as_str() {
            "s" => v_text
                .trim()
                .parse::<usize>()
                .ok()
                .and_then(|i| shared.get(i).cloned())
                .map(VbaValue::Str),
            "str" => {
                if v_text.is_empty() {
                    None
                } else {
                    Some(VbaValue::Str(v_text.clone()))
                }
            }
            "inlineStr" => {
                let inline: String = find_elements(&body, "t")
                    .into_iter()
                    .map(|s| decode_xml_entities(&s))
                    .collect();
                if inline.is_empty() {
                    None
                } else {
                    Some(VbaValue::Str(inline))
                }
            }
            "b" => Some(VbaValue::Bool(v_text.trim() == "1")),
            "e" | "d" => Some(VbaValue::Str(v_text.clone())),
            _ => {
                if v_text.is_empty() {
                    None
                } else {
                    match v_text.trim().parse::<f64>() {
                        Ok(n) => Some(number_value(n)),
                        Err(_) => Some(VbaValue::Str(v_text.clone())),
                    }
                }
            }
        };

        let formula = if is_formula {
            find_elements(&body, "f").into_iter().next().map(|f| {
                let f = decode_xml_entities(&f);
                if f.starts_with('=') {
                    f
                } else {
                    format!("={}", f)
                }
            })
        } else {
            None
        };

        ws.set_cell(
            &addr.to_uppercase(),
            Cell {
                value,
                formula,
                // Току-що прочетено от файла — кешът на Excel е актуален.
                cached_is_stale: false,
            },
        );
    }
    Ok(())
}

/// Цяло число → `Int` (както Excel връща `1`), иначе `Float`.
fn number_value(n: f64) -> VbaValue {
    if n.fract() == 0.0 && n.abs() < 1e15 {
        VbaValue::Int(n as i64)
    } else {
        VbaValue::Float(n)
    }
}

// ---------------------------------------------------------------------------
// Мини XML helpers
// ---------------------------------------------------------------------------

/// Намира всички `<tag ...>body</tag>` блокове.
fn find_blocks(text: &str, tag: &str) -> Vec<String> {
    find_blocks_with_tag(text, tag)
        .into_iter()
        .map(|(_, body)| body)
        .collect()
}

/// `(open_tag_text, body)` за всяко срещане на `<tag ...> ... </tag>`.
/// Обработва и self-closing `<tag ... />` (body = празно).
fn find_blocks_with_tag(text: &str, tag: &str) -> Vec<(String, String)> {
    let mut out = Vec::new();
    let open_pat = format!("<{}", tag);
    let close_pat = format!("</{}>", tag);
    let mut pos = 0;
    while let Some(rel) = text[pos..].find(&open_pat) {
        let start = pos + rel;
        let after = &text[start + open_pat.len()..];
        let next_char = after.chars().next();
        let valid = matches!(
            next_char,
            Some(' ') | Some('\t') | Some('\n') | Some('\r') | Some('>') | Some('/')
        );
        if !valid {
            pos = start + open_pat.len();
            continue;
        }
        let open_end_rel = match after.find('>') {
            Some(e) => e,
            None => break,
        };
        let open_tag = text[start..start + open_pat.len() + open_end_rel + 1].to_string();
        let after_open = start + open_pat.len() + open_end_rel + 1;
        if open_tag.ends_with("/>") {
            out.push((open_tag, String::new()));
            pos = after_open;
            continue;
        }
        match text[after_open..].find(&close_pat) {
            Some(ce) => {
                let body = text[after_open..after_open + ce].to_string();
                out.push((open_tag, body));
                pos = after_open + ce + close_pat.len();
            }
            None => break,
        }
    }
    out
}

/// Съдържание на всички `<tag>...</tag>`.
fn find_elements(text: &str, tag: &str) -> Vec<String> {
    let mut out = Vec::new();
    let open_pat = format!("<{}", tag);
    let close_pat = format!("</{}>", tag);
    let mut pos = 0;
    while let Some(rel) = text[pos..].find(&open_pat) {
        let start = pos + rel;
        let after = &text[start + open_pat.len()..];
        let valid = matches!(
            after.chars().next(),
            Some('>') | Some(' ') | Some('\t') | Some('\n') | Some('\r') | Some('/')
        );
        if !valid {
            pos = start + open_pat.len();
            continue;
        }
        let open_end_rel = match after.find('>') {
            Some(e) => e,
            None => break,
        };
        let open_tag = &text[start..start + open_pat.len() + open_end_rel + 1];
        let after_open = start + open_pat.len() + open_end_rel + 1;
        if open_tag.ends_with("/>") {
            out.push(String::new());
            pos = after_open;
            continue;
        }
        match text[after_open..].find(&close_pat) {
            Some(ce) => {
                out.push(text[after_open..after_open + ce].to_string());
                pos = after_open + ce + close_pat.len();
            }
            None => break,
        }
    }
    out
}

/// Всички open-тагове `<tag ...>` като текст (за атрибути).
fn find_all_tags(text: &str, tag: &str) -> Vec<String> {
    let mut out = Vec::new();
    let open_pat = format!("<{}", tag);
    let mut pos = 0;
    while let Some(rel) = text[pos..].find(&open_pat) {
        let start = pos + rel;
        let after = &text[start + open_pat.len()..];
        let valid = matches!(
            after.chars().next(),
            Some('>') | Some(' ') | Some('\t') | Some('\n') | Some('\r') | Some('/')
        );
        if !valid {
            pos = start + open_pat.len();
            continue;
        }
        let open_end_rel = match after.find('>') {
            Some(e) => e,
            None => break,
        };
        out.push(text[start..start + open_pat.len() + open_end_rel + 1].to_string());
        pos = start + open_pat.len() + open_end_rel + 1;
    }
    out
}

/// Стойност на атрибут `name="value"` от текста на open tag.
fn attr(tag: &str, name: &str) -> Option<String> {
    let pat = format!(" {}=\"", name);
    let start = tag.find(&pat)? + pat.len();
    let end = tag[start..].find('"')? + start;
    Some(tag[start..end].to_string())
}

/// Атрибут по суфикс на името (напр. `:id` хваща `r:id`).
fn attr_suffix(tag: &str, suffix: &str) -> Option<String> {
    let bytes: Vec<char> = tag.chars().collect();
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == ' ' {
            let name_start = i + 1;
            let mut j = name_start;
            while j < bytes.len() && bytes[j] != '=' && bytes[j] != '>' && bytes[j] != ' ' {
                j += 1;
            }
            if j < bytes.len() && bytes[j] == '=' && j + 1 < bytes.len() && bytes[j + 1] == '"' {
                let name: String = bytes[name_start..j].iter().collect();
                let val_start = j + 2;
                if let Some(close_rel) = bytes[val_start..].iter().position(|&c| c == '"') {
                    let val: String = bytes[val_start..val_start + close_rel].iter().collect();
                    if name.ends_with(suffix) {
                        return Some(val);
                    }
                    i = val_start + close_rel + 1;
                    continue;
                }
            }
        }
        i += 1;
    }
    None
}

/// Декодира `&lt; &gt; &amp; &quot; &apos;` и `&#NN;`/`&#xHH;`.
fn decode_xml_entities(s: &str) -> String {
    if !s.contains('&') {
        return s.to_string();
    }
    let mut out = String::with_capacity(s.len());
    let mut rest = s;
    while let Some(amp) = rest.find('&') {
        out.push_str(&rest[..amp]);
        let tail = &rest[amp..];
        if let Some(semi) = tail.find(';') {
            let ent = &tail[1..semi];
            let decoded = match ent {
                "lt" => Some('<'),
                "gt" => Some('>'),
                "amp" => Some('&'),
                "quot" => Some('"'),
                "apos" => Some('\''),
                _ if ent.starts_with("#x") || ent.starts_with("#X") => {
                    u32::from_str_radix(&ent[2..], 16)
                        .ok()
                        .and_then(char::from_u32)
                }
                _ if ent.starts_with('#') => ent[1..].parse::<u32>().ok().and_then(char::from_u32),
                _ => None,
            };
            if let Some(ch) = decoded {
                out.push(ch);
                rest = &tail[semi + 1..];
                continue;
            }
        }
        out.push('&');
        rest = &tail[1..];
    }
    out.push_str(rest);
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn decodes_entities() {
        assert_eq!(decode_xml_entities("a&lt;b &amp; c&quot;d"), "a<b & c\"d");
        assert_eq!(decode_xml_entities("&#65;&#x42;"), "AB");
        assert_eq!(decode_xml_entities("no entities"), "no entities");
        assert_eq!(decode_xml_entities("5 & 6"), "5 & 6");
    }

    #[test]
    fn finds_elements() {
        let xml = r#"<si><t>hello</t></si>"#;
        assert_eq!(find_elements(xml, "t"), vec!["hello".to_string()]);
    }

    #[test]
    fn finds_attrs() {
        let tag = r#"<c r="B3" t="s" s="1">"#;
        assert_eq!(attr(tag, "r"), Some("B3".to_string()));
        assert_eq!(attr(tag, "t"), Some("s".to_string()));
        assert_eq!(attr(tag, "zz"), None);
    }

    #[test]
    fn attr_suffix_for_r_id() {
        let tag = r#"<sheet name="Data" sheetId="2" r:id="rId3"/>"#;
        assert_eq!(attr_suffix(tag, ":id"), Some("rId3".to_string()));
        assert_eq!(attr(tag, "name"), Some("Data".to_string()));
    }

    #[test]
    fn find_blocks_handles_self_closing() {
        let xml = r#"<row><c r="A1"/><c r="B1"><v>5</v></c></row>"#;
        let blocks = find_blocks_with_tag(xml, "c");
        assert_eq!(blocks.len(), 2);
        assert_eq!(attr(&blocks[0].0, "r"), Some("A1".to_string()));
        assert!(blocks[0].1.is_empty());
        assert_eq!(attr(&blocks[1].0, "r"), Some("B1".to_string()));
        assert_eq!(blocks[1].1, "<v>5</v>");
    }

    #[test]
    fn resolve_paths() {
        assert_eq!(
            resolve_xl_path("worksheets/sheet1.xml"),
            "xl/worksheets/sheet1.xml"
        );
        assert_eq!(
            resolve_xl_path("/xl/worksheets/sheet1.xml"),
            "xl/worksheets/sheet1.xml"
        );
    }
}

#[cfg(test)]
mod xlsx_integration_tests {
    use super::*;
    use crate::excel::zip::build_zip;

    /// Строи минимален валиден `.xlsx` в паметта.
    fn sample_xlsx() -> Vec<u8> {
        let workbook = r#"<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Данни" sheetId="1" r:id="rId1"/>
    <sheet name="Summary" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"#;

        let rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>"#;

        let shared = r#"<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3" uniqueCount="3">
  <si><t>Продажби</t></si>
  <si><t>Име</t></si>
  <si><t>Иван &amp; Петър</t></si>
</sst>"#;

        let sheet1 = r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>0</v></c>
      <c r="B1" t="s"><v>1</v></c>
      <c r="C1"><v>42</v></c>
    </row>
    <row r="2">
      <c r="A2" t="s"><v>2</v></c>
      <c r="B2"><v>3.5</v></c>
      <c r="C2" t="b"><v>1</v></c>
      <c r="D2" t="e"><v>#N/A</v></c>
      <c r="E2"><f>SUM(B1:B2)</f><v>45.5</v></c>
    </row>
  </sheetData>
</worksheet>"#;

        let sheet2 = r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData>
</worksheet>"#;

        build_zip(&[
            ("xl/workbook.xml", workbook.as_bytes()),
            ("xl/_rels/workbook.xml.rels", rels.as_bytes()),
            ("xl/sharedStrings.xml", shared.as_bytes()),
            ("xl/worksheets/sheet1.xml", sheet1.as_bytes()),
            ("xl/worksheets/sheet2.xml", sheet2.as_bytes()),
        ])
    }

    #[test]
    fn reads_sheets_in_order() {
        let wb = read_xlsx(&sample_xlsx()).unwrap();
        assert_eq!(wb.sheets.len(), 2);
        assert_eq!(wb.sheets[0].name, "Данни");
        assert_eq!(wb.sheets[1].name, "Summary");
    }

    #[test]
    fn reads_numbers_strings_bool_errors() {
        let wb = read_xlsx(&sample_xlsx()).unwrap();
        let ws = &wb.sheets[0];
        assert_eq!(
            ws.get_cell("A1").vba_value(),
            VbaValue::Str("Продажби".into())
        );
        assert_eq!(ws.get_cell("B1").vba_value(), VbaValue::Str("Име".into()));
        assert_eq!(ws.get_cell("C1").vba_value(), VbaValue::Int(42));
        assert_eq!(ws.get_cell("B2").vba_value(), VbaValue::Float(3.5));
        assert_eq!(ws.get_cell("C2").vba_value(), VbaValue::Bool(true));
        assert_eq!(ws.get_cell("D2").vba_value(), VbaValue::Str("#N/A".into()));
    }

    #[test]
    fn decodes_ampersand_in_shared_string() {
        let wb = read_xlsx(&sample_xlsx()).unwrap();
        assert_eq!(
            wb.sheets[0].get_cell("A2").vba_value(),
            VbaValue::Str("Иван & Петър".into())
        );
    }

    #[test]
    fn reads_formula_and_cached_value() {
        let wb = read_xlsx(&sample_xlsx()).unwrap();
        let e2 = wb.sheets[0].get_cell("E2");
        assert_eq!(e2.formula.as_deref(), Some("=SUM(B1:B2)"));
        assert_eq!(e2.vba_value(), VbaValue::Float(45.5));
    }

    #[test]
    fn tracks_used_range() {
        let wb = read_xlsx(&sample_xlsx()).unwrap();
        let ws = &wb.sheets[0];
        assert_eq!(ws.max_row, 2);
        assert_eq!(ws.max_col, 5); // E
    }

    #[test]
    fn empty_cell_is_empty() {
        let wb = read_xlsx(&sample_xlsx()).unwrap();
        assert_eq!(wb.sheets[0].get_cell("Z99").vba_value(), VbaValue::Empty);
    }

    #[test]
    fn sheet_lookup_by_name_and_index() {
        let wb = read_xlsx(&sample_xlsx()).unwrap();
        assert_eq!(wb.sheet("summary").unwrap().name, "Summary");
        assert_eq!(wb.sheet_by_index(1).unwrap().name, "Данни");
        assert!(wb.sheet_by_index(3).is_none());
    }

    #[test]
    fn not_xlsx_errors() {
        assert!(read_xlsx(b"random bytes").is_err());
    }
}
