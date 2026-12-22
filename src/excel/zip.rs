//! Минимален ZIP reader/writer — за `.xlsx` (който е ZIP архив).
//!
//! **Четене:** минаваме по End-of-Central-Directory (EOCD) → централен
//! директориум → локални header-и и разархивираме само поискания файл.
//! Поддържаме методи `0` (Stored) и `8` (Deflate, през `miniz_oxide`).
//!
//! **Писане:** само за тестове — създава валиден ZIP с метода Stored, за да
//! генерираме `.xlsx` в паметта без външни файлове.
//!
//! Няма поддръжка на ZIP64, шифроване, multi-disk — за `.xlsx` не са нужни.

use crate::error::{VbaError, VbaResult};

/// Един файл в архива.
#[derive(Debug, Clone)]
pub struct ZipEntry {
    pub name: String,
    /// Метод на компресия (0 = Stored, 8 = Deflate).
    pub method: u16,
    pub compressed_size: usize,
    pub uncompressed_size: usize,
    /// Отместване на локалния header в архива.
    pub local_offset: usize,
}

/// Отворен ZIP архив (данните се държат в паметта).
pub struct ZipArchive<'a> {
    data: &'a [u8],
    entries: Vec<ZipEntry>,
}

impl<'a> ZipArchive<'a> {
    /// Парсва централния директориум.
    pub fn new(data: &'a [u8]) -> VbaResult<Self> {
        let eocd = find_eocd(data)?;
        let cd_offset = read_u32(data, eocd + 16)? as usize;
        let cd_count = read_u16(data, eocd + 10)? as usize;

        let mut entries = Vec::with_capacity(cd_count);
        let mut p = cd_offset;
        for _ in 0..cd_count {
            if read_u32(data, p)? != 0x0201_4b50 {
                return Err(VbaError::runtime("ZIP: bad central directory signature"));
            }
            let method = read_u16(data, p + 10)?;
            let compressed_size = read_u32(data, p + 20)? as usize;
            let uncompressed_size = read_u32(data, p + 24)? as usize;
            let name_len = read_u16(data, p + 28)? as usize;
            let extra_len = read_u16(data, p + 30)? as usize;
            let comment_len = read_u16(data, p + 32)? as usize;
            let local_offset = read_u32(data, p + 42)? as usize;

            let name_start = p + 46;
            let name_end = name_start + name_len;
            if name_end > data.len() {
                return Err(VbaError::runtime("ZIP: file name outside the data"));
            }
            let name = String::from_utf8_lossy(&data[name_start..name_end]).to_string();

            entries.push(ZipEntry {
                name,
                method,
                compressed_size,
                uncompressed_size,
                local_offset,
            });
            p = name_end + extra_len + comment_len;
        }

        Ok(ZipArchive { data, entries })
    }

    /// Списък с имената на файловете.
    pub fn names(&self) -> Vec<&str> {
        self.entries.iter().map(|e| e.name.as_str()).collect()
    }

    /// Намира запис по име (точно съвпадение, както е в ZIP).
    pub fn find(&self, name: &str) -> Option<&ZipEntry> {
        self.entries.iter().find(|e| e.name == name)
    }

    /// Разархивира файл по име.
    pub fn read(&self, name: &str) -> VbaResult<Vec<u8>> {
        let entry = self
            .find(name)
            .ok_or_else(|| VbaError::runtime(format!("ZIP: missing '{}'", name)))?;
        self.read_entry(entry)
    }

    /// Разархивира подаден запис.
    pub fn read_entry(&self, entry: &ZipEntry) -> VbaResult<Vec<u8>> {
        let data = self.data;
        let lo = entry.local_offset;
        if read_u32(data, lo)? != 0x0403_4b50 {
            return Err(VbaError::runtime(format!(
                "ZIP: bad local header for '{}'",
                entry.name
            )));
        }
        let name_len = read_u16(data, lo + 26)? as usize;
        let extra_len = read_u16(data, lo + 28)? as usize;
        let start = lo + 30 + name_len + extra_len;
        let end = start
            .checked_add(entry.compressed_size)
            .ok_or_else(|| VbaError::runtime("ZIP: wrong size"))?;
        if end > data.len() {
            return Err(VbaError::runtime(format!(
                "ZIP: data of '{}' outside the archive",
                entry.name
            )));
        }
        let raw = &data[start..end];

        match entry.method {
            0 => Ok(raw.to_vec()),
            8 => miniz_oxide::inflate::decompress_to_vec(raw).map_err(|e| {
                VbaError::runtime(format!("ZIP: inflate of '{}' failed: {:?}", entry.name, e))
            }),
            m => Err(VbaError::runtime(format!(
                "ZIP: unsupported method {} for '{}'",
                m, entry.name
            ))),
        }
    }
}

// ---------------------------------------------------------------------------
// Помощни за четене (little-endian)
// ---------------------------------------------------------------------------

fn read_u16(data: &[u8], off: usize) -> VbaResult<u16> {
    if off + 2 > data.len() {
        return Err(VbaError::runtime("ZIP: read outside the data (u16)"));
    }
    Ok(u16::from_le_bytes([data[off], data[off + 1]]))
}

fn read_u32(data: &[u8], off: usize) -> VbaResult<u32> {
    if off + 4 > data.len() {
        return Err(VbaError::runtime("ZIP: read outside the data (u32)"));
    }
    Ok(u32::from_le_bytes([
        data[off],
        data[off + 1],
        data[off + 2],
        data[off + 3],
    ]))
}

/// Търси End-of-Central-Directory от края (може да има коментар до 65535 байта).
fn find_eocd(data: &[u8]) -> VbaResult<usize> {
    if data.len() < 22 {
        return Err(VbaError::runtime("ZIP: file too small"));
    }
    let min_pos = data.len().saturating_sub(22 + 65535);
    let mut pos = data.len() - 22;
    loop {
        if read_u32(data, pos)? == 0x0605_4b50 {
            return Ok(pos);
        }
        if pos == min_pos {
            break;
        }
        pos -= 1;
    }
    Err(VbaError::runtime(
        "ZIP: EOCD not found (is this a ZIP file?)",
    ))
}

// ---------------------------------------------------------------------------
// Писане (само за тестове — създава Stored ZIP в паметта)
// ---------------------------------------------------------------------------

/// Създава ZIP архив (метод Stored) от списък `(име, съдържание)`.
///
/// Използва се в тестовете, за да генерираме валиден `.xlsx` без файлове.
pub fn build_zip(files: &[(&str, &[u8])]) -> Vec<u8> {
    let items: Vec<(&str, Vec<u8>, u16)> =
        files.iter().map(|(n, c)| (*n, c.to_vec(), 0u16)).collect();
    build_zip_with(&items)
}

/// Създава ZIP с Deflate (метод 8) — за да тестваме inflate пътя.
pub fn build_zip_deflate(files: &[(&str, &[u8])]) -> Vec<u8> {
    let items: Vec<(&str, Vec<u8>, u16)> = files
        .iter()
        .map(|(n, c)| (*n, miniz_oxide::deflate::compress_to_vec(c, 6), 8u16))
        .collect();
    build_zip_with(&items)
}

/// Общ конструктор: `(име, компресирани данни, метод)`.
fn build_zip_with(files: &[(&str, Vec<u8>, u16)]) -> Vec<u8> {
    let mut out = Vec::new();
    let mut central = Vec::new();

    for (name, content, method) in files {
        let offset = out.len();
        let crc = crc32_uncompressed(content, *method);
        let csize = content.len() as u32;
        let usize_ = uncompressed_len(content, *method);
        let name_bytes = name.as_bytes();

        // Локален file header
        out.extend_from_slice(&0x0403_4b50u32.to_le_bytes());
        out.extend_from_slice(&20u16.to_le_bytes()); // version needed
        out.extend_from_slice(&0u16.to_le_bytes()); // flags
        out.extend_from_slice(&method.to_le_bytes()); // method
        out.extend_from_slice(&0u16.to_le_bytes()); // mod time
        out.extend_from_slice(&0u16.to_le_bytes()); // mod date
        out.extend_from_slice(&crc.to_le_bytes());
        out.extend_from_slice(&csize.to_le_bytes()); // compressed
        out.extend_from_slice(&usize_.to_le_bytes()); // uncompressed
        out.extend_from_slice(&(name_bytes.len() as u16).to_le_bytes());
        out.extend_from_slice(&0u16.to_le_bytes()); // extra len
        out.extend_from_slice(name_bytes);
        out.extend_from_slice(content);

        // Централен директориум запис
        central.extend_from_slice(&0x0201_4b50u32.to_le_bytes());
        central.extend_from_slice(&20u16.to_le_bytes()); // version made by
        central.extend_from_slice(&20u16.to_le_bytes()); // version needed
        central.extend_from_slice(&0u16.to_le_bytes()); // flags
        central.extend_from_slice(&method.to_le_bytes());
        central.extend_from_slice(&0u16.to_le_bytes()); // time
        central.extend_from_slice(&0u16.to_le_bytes()); // date
        central.extend_from_slice(&crc.to_le_bytes());
        central.extend_from_slice(&csize.to_le_bytes());
        central.extend_from_slice(&usize_.to_le_bytes());
        central.extend_from_slice(&(name_bytes.len() as u16).to_le_bytes());
        central.extend_from_slice(&0u16.to_le_bytes()); // extra
        central.extend_from_slice(&0u16.to_le_bytes()); // comment
        central.extend_from_slice(&0u16.to_le_bytes()); // disk
        central.extend_from_slice(&0u16.to_le_bytes()); // internal attrs
        central.extend_from_slice(&0u32.to_le_bytes()); // external attrs
        central.extend_from_slice(&(offset as u32).to_le_bytes());
        central.extend_from_slice(name_bytes);
    }

    let central_offset = out.len() as u32;
    let central_size = central.len() as u32;
    out.extend_from_slice(&central);

    // EOCD
    out.extend_from_slice(&0x0605_4b50u32.to_le_bytes());
    out.extend_from_slice(&0u16.to_le_bytes()); // disk
    out.extend_from_slice(&0u16.to_le_bytes()); // cd start disk
    out.extend_from_slice(&(files.len() as u16).to_le_bytes()); // entries on disk
    out.extend_from_slice(&(files.len() as u16).to_le_bytes()); // total entries
    out.extend_from_slice(&central_size.to_le_bytes());
    out.extend_from_slice(&central_offset.to_le_bytes());
    out.extend_from_slice(&0u16.to_le_bytes()); // comment len
    out
}

fn uncompressed_len(data: &[u8], method: u16) -> u32 {
    if method == 0 {
        data.len() as u32
    } else {
        // За deflate: разархивираме, за да вземем реалната дължина.
        miniz_oxide::inflate::decompress_to_vec(data)
            .map(|v| v.len() as u32)
            .unwrap_or(0)
    }
}

fn crc32_uncompressed(data: &[u8], method: u16) -> u32 {
    if method == 0 {
        crc32(data)
    } else {
        miniz_oxide::inflate::decompress_to_vec(data)
            .map(|v| crc32(&v))
            .unwrap_or(0)
    }
}

/// CRC-32 (IEEE), нужен за ZIP header-ите.
pub fn crc32(data: &[u8]) -> u32 {
    let mut crc = 0xFFFF_FFFFu32;
    for &b in data {
        crc ^= b as u32;
        for _ in 0..8 {
            let mask = (crc & 1).wrapping_neg();
            crc = (crc >> 1) ^ (0xEDB8_8320 & mask);
        }
    }
    !crc
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn roundtrip_stored() {
        let zip = build_zip(&[("a.txt", b"hello"), ("dir/b.txt", b"world!")]);
        let arch = ZipArchive::new(&zip).unwrap();
        assert_eq!(arch.names(), vec!["a.txt", "dir/b.txt"]);
        assert_eq!(arch.read("a.txt").unwrap(), b"hello");
        assert_eq!(arch.read("dir/b.txt").unwrap(), b"world!");
    }

    #[test]
    fn missing_file_errors() {
        let zip = build_zip(&[("a.txt", b"x")]);
        let arch = ZipArchive::new(&zip).unwrap();
        assert!(arch.read("nope.txt").is_err());
    }

    #[test]
    fn not_a_zip_errors() {
        assert!(ZipArchive::new(b"this is not a zip file at all").is_err());
    }

    #[test]
    fn crc32_known_value() {
        // CRC32("123456789") = 0xCBF43926
        assert_eq!(crc32(b"123456789"), 0xCBF4_3926);
    }

    #[test]
    fn inflate_deflated_entry() {
        // Истински Deflate запис (метод 8) — проверява и ZIP header-а, и inflate.
        let original = b"<x>deflated content for the test</x>";
        let zip = build_zip_deflate(&[("f.xml", original)]);
        let arch = ZipArchive::new(&zip).unwrap();
        assert_eq!(arch.find("f.xml").unwrap().method, 8);
        assert_eq!(arch.read("f.xml").unwrap(), original);
    }
}
