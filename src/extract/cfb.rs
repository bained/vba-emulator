//! Минимален CFB (Compound File Binary) reader.
//!
//! [MS-CFB] дефинира контейнер с:
//! - Header (512 байта) — signature `D0 CF 11 E0 A1 B1 1A E1`
//! - FAT (File Allocation Table) — вериги от сектори
//! - Directory — записи за потоци/съхранение
//!
//! Поддържаме само четене (non-writing), което е достатъчно за извличане на
//! `dir` и `_VBA_PROJECT` потоци от `vbaProject.bin`.

use crate::error::{VbaError, VbaResult};

const CFB_SIG: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
const FREESECT: u32 = 0xFFFFFFFF;
const ENDOFCHAIN: u32 = 0xFFFFFFFE;

#[derive(Debug, Clone)]
pub struct DirectoryEntry {
    pub name: String,
    pub kind: EntryKind,
    pub start_sector: u32,
    pub size: u64,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum EntryKind {
    Empty = 0,
    Storage = 1,
    Stream = 2,
    Root = 5,
}

impl EntryKind {
    fn from_u8(n: u8) -> Self {
        match n {
            0 => EntryKind::Empty,
            1 => EntryKind::Storage,
            2 => EntryKind::Stream,
            5 => EntryKind::Root,
            _ => EntryKind::Empty,
        }
    }
}

#[derive(Debug, Clone)]
pub struct CompoundFile {
    bytes: Vec<u8>,
    pub sector_size: usize,
    fat: Vec<u32>,
    mini_fat: Vec<u32>,
    entries: Vec<DirectoryEntry>,
    mini_stream: Vec<u8>,
}

impl CompoundFile {
    /// Отваря CFB от байтове.
    pub fn open(data: Vec<u8>) -> VbaResult<Self> {
        if data.len() < 512 || data[0..8] != CFB_SIG {
            return Err(VbaError::runtime(
                "CFB: invalid signature or file too small",
            ));
        }
        let sector_shift = u16::from_le_bytes([data[30], data[31]]) as usize;
        let sector_size = 1usize << sector_shift;
        if sector_size < 512 || sector_size > 65536 {
            return Err(VbaError::runtime(format!(
                "CFB: invalid sector_size={}",
                sector_size
            )));
        }
        let mini_sector_size = 1usize << (u16::from_le_bytes([data[32], data[33]]) as usize);

        let num_fat_sectors = u32::from_le_bytes([data[44], data[45], data[46], data[47]]) as usize;
        let first_dir_sector = u32::from_le_bytes([data[48], data[49], data[50], data[51]]);
        let first_mini_fat_sector = u32::from_le_bytes([data[60], data[61], data[62], data[63]]);
        let num_mini_fat_sectors =
            u32::from_le_bytes([data[64], data[65], data[66], data[67]]) as usize;
        let first_difat_sector = u32::from_le_bytes([data[68], data[69], data[70], data[71]]);
        let num_difat_sectors =
            u32::from_le_bytes([data[72], data[73], data[74], data[75]]) as usize;

        // DIFAT — списък с FAT сектори
        let mut difat: Vec<u32> = Vec::new();
        for i in 0..109 {
            let off = 0x4C + i * 4;
            let v = u32::from_le_bytes([data[off], data[off + 1], data[off + 2], data[off + 3]]);
            if v != FREESECT && difat.len() < num_fat_sectors {
                difat.push(v);
            }
        }
        if num_difat_sectors > 0 {
            let mut sec = first_difat_sector;
            let mut guard = 0;
            while sec != ENDOFCHAIN && difat.len() < num_fat_sectors && guard < 10000 {
                let off = sector_offset(sec, sector_size)?;
                if off + sector_size > data.len() {
                    break;
                }
                for i in 0..(sector_size / 4 - 1) {
                    if difat.len() >= num_fat_sectors {
                        break;
                    }
                    let so = off + i * 4;
                    let v =
                        u32::from_le_bytes([data[so], data[so + 1], data[so + 2], data[so + 3]]);
                    if v != FREESECT {
                        difat.push(v);
                    }
                }
                let nxt = off + sector_size - 4;
                sec = u32::from_le_bytes([data[nxt], data[nxt + 1], data[nxt + 2], data[nxt + 3]]);
                guard += 1;
            }
        }

        let mut fat: Vec<u32> = Vec::new();
        for sec in &difat {
            let off = sector_offset(*sec, sector_size)?;
            if off + sector_size > data.len() {
                continue;
            }
            for i in 0..(sector_size / 4) {
                let so = off + i * 4;
                fat.push(u32::from_le_bytes([
                    data[so],
                    data[so + 1],
                    data[so + 2],
                    data[so + 3],
                ]));
            }
        }

        let mut mini_fat: Vec<u32> = Vec::new();
        if num_mini_fat_sectors > 0 {
            let mut sec = first_mini_fat_sector;
            let mut count = 0;
            while sec != ENDOFCHAIN && count < num_mini_fat_sectors {
                let off = sector_offset(sec, sector_size)?;
                if off + sector_size > data.len() {
                    break;
                }
                for i in 0..(sector_size / 4) {
                    let so = off + i * 4;
                    mini_fat.push(u32::from_le_bytes([
                        data[so],
                        data[so + 1],
                        data[so + 2],
                        data[so + 3],
                    ]));
                }
                sec = *fat.get(sec as usize).unwrap_or(&ENDOFCHAIN);
                count += 1;
            }
        }

        let dir_bytes = read_chain(&data, &fat, first_dir_sector, sector_size)?;
        let entries = parse_directory(&dir_bytes);

        // Mini stream е потокът на root (entry 0)
        let root = entries.first().cloned().unwrap_or(DirectoryEntry {
            name: String::new(),
            kind: EntryKind::Root,
            start_sector: ENDOFCHAIN,
            size: 0,
        });
        let mini_stream =
            read_chain(&data, &fat, root.start_sector, sector_size).unwrap_or_default();

        // mini_sector_size се пази за read_stream; тук го игнорираме за простота —
        // използваме стандартно 64 байта (обикновено е 64).
        let _ = mini_sector_size;

        Ok(CompoundFile {
            bytes: data,
            sector_size,
            fat,
            mini_fat,
            entries,
            mini_stream,
        })
    }

    pub fn streams(&self) -> Vec<&DirectoryEntry> {
        self.entries
            .iter()
            .filter(|e| e.kind == EntryKind::Stream)
            .collect()
    }

    pub fn find_stream(&self, name: &str) -> Option<&DirectoryEntry> {
        let want = name.to_lowercase();
        self.entries
            .iter()
            .find(|e| e.kind == EntryKind::Stream && e.name.to_lowercase() == want)
    }

    pub fn read_stream(&self, entry: &DirectoryEntry) -> VbaResult<Vec<u8>> {
        let size = entry.size as usize;
        if size < 4096 {
            // чете от mini stream, mini sector = 64 байта (стандарт)
            let mini_sector_size = 64usize;
            let mut out: Vec<u8> = Vec::with_capacity(size);
            let mut pos = entry.start_sector;
            let mut guard = 0;
            while pos != ENDOFCHAIN && pos != FREESECT && out.len() < size && guard < 1_000_000 {
                let off = (pos as usize) * mini_sector_size;
                if off + mini_sector_size > self.mini_stream.len() {
                    break;
                }
                let n = (size - out.len()).min(mini_sector_size);
                out.extend_from_slice(&self.mini_stream[off..off + n]);
                pos = *self.mini_fat.get(pos as usize).unwrap_or(&ENDOFCHAIN);
                guard += 1;
            }
            out.truncate(size);
            Ok(out)
        } else {
            read_chain_n(
                &self.bytes,
                &self.fat,
                entry.start_sector,
                self.sector_size,
                size,
            )
        }
    }
}

fn parse_directory(dir_bytes: &[u8]) -> Vec<DirectoryEntry> {
    let mut entries = Vec::new();
    let count = dir_bytes.len() / 128;
    for i in 0..count {
        let off = i * 128;
        let name_len = u16::from_le_bytes([dir_bytes[off + 64], dir_bytes[off + 65]]) as usize;
        let kind = EntryKind::from_u8(dir_bytes[off + 66]);
        let start_sector = u32::from_le_bytes([
            dir_bytes[off + 116],
            dir_bytes[off + 117],
            dir_bytes[off + 118],
            dir_bytes[off + 119],
        ]);
        let size = u64::from_le_bytes([
            dir_bytes[off + 120],
            dir_bytes[off + 121],
            dir_bytes[off + 122],
            dir_bytes[off + 123],
            dir_bytes[off + 124],
            dir_bytes[off + 125],
            dir_bytes[off + 126],
            dir_bytes[off + 127],
        ]);
        let mut name = String::new();
        if kind != EntryKind::Empty && name_len >= 2 {
            let chars = name_len / 2 - 1;
            for c in 0..chars {
                let lo = dir_bytes[off + c * 2] as u16;
                let hi = dir_bytes[off + c * 2 + 1] as u16;
                name.push(char::from_u32(((hi << 8) | lo) as u32).unwrap_or('?'));
            }
        }
        entries.push(DirectoryEntry {
            name,
            kind,
            start_sector,
            size,
        });
    }
    entries
}

fn sector_offset(sec: u32, sector_size: usize) -> VbaResult<usize> {
    512usize
        .checked_add(
            (sec as usize)
                .checked_mul(sector_size)
                .ok_or_else(|| VbaError::runtime("CFB: overflow"))?,
        )
        .ok_or_else(|| VbaError::runtime("CFB: overflow"))
}

fn read_chain(data: &[u8], fat: &[u32], start: u32, sector_size: usize) -> VbaResult<Vec<u8>> {
    let mut out = Vec::new();
    let mut sec = start;
    let mut guard = 0;
    while sec != ENDOFCHAIN && sec != FREESECT && (sec as usize) < fat.len() && guard < 1_000_000 {
        let off = sector_offset(sec, sector_size)?;
        if off + sector_size > data.len() {
            break;
        }
        out.extend_from_slice(&data[off..off + sector_size]);
        sec = fat[sec as usize];
        guard += 1;
    }
    Ok(out)
}

fn read_chain_n(
    data: &[u8],
    fat: &[u32],
    start: u32,
    sector_size: usize,
    want: usize,
) -> VbaResult<Vec<u8>> {
    let mut out = Vec::with_capacity(want.min(65536));
    let mut sec = start;
    let mut guard = 0;
    while sec != ENDOFCHAIN
        && sec != FREESECT
        && (sec as usize) < fat.len()
        && out.len() < want
        && guard < 1_000_000
    {
        let off = sector_offset(sec, sector_size)?;
        if off + sector_size > data.len() {
            break;
        }
        let n = (want - out.len()).min(sector_size);
        out.extend_from_slice(&data[off..off + n]);
        sec = fat[sec as usize];
        guard += 1;
    }
    Ok(out)
}
