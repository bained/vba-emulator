//! Парсер на `dir` stream от vbaProject.bin ([MS-OVBA] §2.3.4.2).
//!
//! `dir` съдържа метаданни за всички модули: име, offset, вид
//! (Standard/Class/Document/Form).
//!
//! Формат: поредица от фиксирани/променливи полета, които водят до списък
//! от module records с MODULEOFFSET, MODULENAME, MODULESTREAMNAME, MODULETYPE.

use crate::error::VbaResult;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ModuleKind {
    Standard,
    Class,
    Document,
    Form,
    Unknown,
}

#[derive(Debug, Clone)]
pub struct ModuleInfo {
    pub name: String,
    pub stream_name: String,
    pub offset: usize,
    pub kind: ModuleKind,
}

pub fn parse_dir_stream(dir: &[u8]) -> VbaResult<Vec<ModuleInfo>> {
    let mut modules: Vec<ModuleInfo> = Vec::new();
    let mut pos = 0;

    // PROJECTSYSKIND(4) + PROJECTLCID(4) + PROJECTLCIDINVOKE(4) + PROJECTCODEPAGE(2)
    skip(&mut pos, 14, dir.len())?;
    // PROJECTNAME — 1 байт len + N
    read_short_string(&mut pos, dir)?;
    // PROJECTDOCSTRING
    skip_docstring(&mut pos, dir)?;
    // PROJECTHELPFILEPATH
    skip_helpfile(&mut pos, dir)?;
    // PROJECTHELPCONTEXT(4) + PROJECTLIBFLAGS(4) + PROJECTVERSION(6) + PROJECTCOOKIE(2)
    skip(&mut pos, 16, dir.len())?;

    loop {
        if pos + 2 > dir.len() {
            break;
        }
        let b0 = dir[pos];
        let _b1 = dir[pos + 1];
        if b0 == 0 {
            // Terminator на module records
            break;
        }
        if pos + 4 > dir.len() {
            break;
        }
        let offset =
            u32::from_le_bytes([dir[pos], dir[pos + 1], dir[pos + 2], dir[pos + 3]]) as usize;
        pos += 4;
        let name = read_short_string(&mut pos, dir)?;
        let stream_name = read_short_string(&mut pos, dir)?;
        // резервиран UCS-2 string (обикновено 0)
        let ucs2_len = if pos + 2 <= dir.len() {
            u16::from_le_bytes([dir[pos], dir[pos + 1]]) as usize
        } else {
            0
        };
        pos += 2 + ucs2_len * 2;
        // MODULEDOCSTRING (2 байта len + N) + резервиран
        skip_docstring(&mut pos, dir)?;
        // MODULEHELPCONTEXT (4) + MODULECOOKIE (2)
        skip(&mut pos, 6, dir.len())?;
        // MODULETYPE (2 байта)
        if pos + 2 > dir.len() {
            break;
        }
        let proc_kind = u16::from_le_bytes([dir[pos], dir[pos + 1]]) as u32;
        pos += 2;
        let kind = map_proc_kind(proc_kind);

        modules.push(ModuleInfo {
            name,
            stream_name,
            offset,
            kind,
        });
    }

    Ok(modules)
}

fn map_proc_kind(kind: u32) -> ModuleKind {
    match kind {
        0x0021 => ModuleKind::Standard,
        0x0022 => ModuleKind::Class,
        0x0023 => ModuleKind::Document,
        0x0063 => ModuleKind::Form,
        _ => ModuleKind::Unknown,
    }
}

fn read_short_string(pos: &mut usize, dir: &[u8]) -> VbaResult<String> {
    if *pos >= dir.len() {
        return Ok(String::new());
    }
    let len = dir[*pos] as usize;
    *pos += 1;
    if *pos + len > dir.len() {
        return Ok(String::new());
    }
    let s = String::from_utf8_lossy(&dir[*pos..*pos + len]).to_string();
    *pos += len;
    Ok(s)
}

fn skip_docstring(pos: &mut usize, dir: &[u8]) -> VbaResult<()> {
    if *pos + 2 > dir.len() {
        return Ok(());
    }
    let len = u16::from_le_bytes([dir[*pos], dir[*pos + 1]]) as usize;
    *pos += 2;
    *pos = (*pos + len).min(dir.len());
    Ok(())
}

fn skip_helpfile(pos: &mut usize, dir: &[u8]) -> VbaResult<()> {
    if *pos + 2 > dir.len() {
        return Ok(());
    }
    let len = u16::from_le_bytes([dir[*pos], dir[*pos + 1]]) as usize;
    *pos += 2;
    *pos = (*pos + len).min(dir.len());
    if *pos + 2 > dir.len() {
        return Ok(());
    }
    let ucs2_len = u16::from_le_bytes([dir[*pos], dir[*pos + 1]]) as usize;
    *pos += 2 + ucs2_len * 2;
    Ok(())
}

fn skip(pos: &mut usize, n: usize, total: usize) -> VbaResult<()> {
    if *pos + n > total {
        // Meek: продължаваме колкото можем — възможно е dir stream-ът да е
        // по-къс от очакваното, без да е фатално.
        *pos = total;
        return Ok(());
    }
    *pos += n;
    Ok(())
}
