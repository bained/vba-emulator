//! MS-OVBA "Compressed Container" decompressor — [MS-OVBA] §2.4.1.3.
//!
//! VBA source-ът в `vbaProject.bin` не е plain text: компресиран е с
//! LZ77-подобен RLE алгоритъм.
//!
//! ## Формат
//!
//! ```text
//! CompressedContainer = 0x01 SignatureByte *CompressedChunk
//!
//! CompressedChunk       = CompressedChunkHeader CompressedChunkData
//! CompressedChunkHeader = u16 (little-endian)
//!     Bits 0-11 : CompressedChunkSize - 3   (размер на ЦЕЛИЯ chunk)
//!     Bits 12-14: reserved (обикновено 0b011)
//!     Bit  15   : CompressedChunkFlag       (1 = компресиран)
//!
//! CompressedChunkData = *TokenSequence
//! TokenSequence       = FlagByte Token*   (до 8 токена, по 1 бит всеки)
//!     бит = 0 → LiteralToken  (1 байт литерал)
//!     бит = 1 → CopyToken     (2 байта back-reference)
//! ```
//!
//! ## CopyToken (§2.4.1.3.19.1)
//!
//! Броят битове за offset зависи от **позицията в chunk-а**:
//!
//! ```text
//! BitCount    = clamp(ceil(log2(current_position)), 4, 12)
//! length_mask = 0xFFFF >> BitCount   (ниски битове)
//! offset_mask = !length_mask         (високи битове)
//!
//! Length = (Token & length_mask) + 3
//! Offset = ((Token & offset_mask) >> (16 - BitCount)) + 1
//! ```
//!
//! Всеки chunk произвежда **най-много 4096 байта** изход.
//!
//! ## Защо не crate
//!
//! Единствената съществуваща Rust имплементация (`oletools_rs`) носи 13
//! зависимости (zip, regex, quick-xml, encoding_rs, uuid…), защото е цял
//! malware-анализ инструмент. Тук имплементацията е ~120 реда и нула deps.

use crate::error::{VbaError, VbaResult};

/// Максимумът изход от един CompressedChunk (фиксиран от формата).
const CHUNK_MAX_OUTPUT: usize = 4096;

const SIGNATURE: u8 = 0x01;
const FLAG_COMPRESSED: u16 = 0x8000;
const SIZE_MASK: u16 = 0x0FFF;
/// `CompressedChunkSize` включва header-а, но полето пази `size - 3`.
const SIZE_BIAS: usize = 3;

/// Декомпресира VBA "Compressed Container".
pub fn decompress_vba(data: &[u8]) -> VbaResult<Vec<u8>> {
    if data.is_empty() {
        return Err(VbaError::runtime(
            "VBA decompress: empty input (no signature)",
        ));
    }
    if data[0] != SIGNATURE {
        return Err(VbaError::runtime(format!(
            "VBA decompress: unexpected signature {:#04x} (expected {:#04x})",
            data[0], SIGNATURE
        )));
    }

    let mut out = Vec::new();
    let mut pos = 1; // след signature
    while pos < data.len() {
        pos = decompress_chunk(data, pos, &mut out)?;
    }
    Ok(out)
}

/// Декомпресира един CompressedChunk; връща позицията след него.
fn decompress_chunk(data: &[u8], pos: usize, out: &mut Vec<u8>) -> VbaResult<usize> {
    if pos + 2 > data.len() {
        return Err(VbaError::runtime("VBA decompress: truncated chunk header"));
    }
    let header = u16::from_le_bytes([data[pos], data[pos + 1]]);
    // Реалният размер на chunk-а (вкл. 2-байтовия header)
    let chunk_size = (header & SIZE_MASK) as usize + SIZE_BIAS;
    let is_compressed = (header & FLAG_COMPRESSED) != 0;

    let body_start = pos + 2;
    let body_end = (pos + chunk_size).min(data.len());
    if body_start > body_end {
        return Err(VbaError::runtime("VBA decompress: chunk outside the data"));
    }
    let body = &data[body_start..body_end];

    if !is_compressed {
        // Raw (uncompressed) chunk — данните са директни.
        let take = body.len().min(CHUNK_MAX_OUTPUT);
        out.extend_from_slice(&body[..take]);
        return Ok(pos + chunk_size);
    }

    decompress_chunk_body(body, out)?;
    Ok(pos + chunk_size)
}

/// Декомпресира тялото на един компресиран chunk (без header-а).
fn decompress_chunk_body(body: &[u8], out: &mut Vec<u8>) -> VbaResult<()> {
    let chunk_start = out.len();
    let mut i = 0usize;

    while i < body.len() && (out.len() - chunk_start) < CHUNK_MAX_OUTPUT {
        // TokenSequence: FlagByte + до 8 токена
        let flags = body[i];
        i += 1;

        for bit in 0..8 {
            if i >= body.len() || (out.len() - chunk_start) >= CHUNK_MAX_OUTPUT {
                break;
            }

            if (flags >> bit) & 1 == 0 {
                // LiteralToken — 1 байт
                out.push(body[i]);
                i += 1;
                continue;
            }

            // CopyToken — 2 байта, little-endian
            if i + 2 > body.len() {
                return Ok(()); // отрязан край: приемаме за край на chunk-а
            }
            let token = u16::from_le_bytes([body[i], body[i + 1]]);
            i += 2;

            let current = out.len() - chunk_start;
            let bit_count = copytoken_bit_count(current);
            let length_mask = 0xFFFFu16 >> bit_count;
            let offset_mask = !length_mask;

            let length = ((token & length_mask) as usize) + 3;
            let offset = (((token & offset_mask) >> (16 - bit_count)) as usize) + 1;

            if offset > current {
                return Err(VbaError::runtime(format!(
                    "VBA decompress: invalid offset {} (position {})",
                    offset, current
                )));
            }

            // LZ77 копиране от вече декомпресирания изход. `offset` е
            // разстояние назад от текущата позиция в ТОЗИ chunk.
            // Припокриване е нормално (length може > offset) — така работи форматът.
            let start = out.len() - offset;
            let mut written = 0usize;
            while written < length && (out.len() - chunk_start) < CHUNK_MAX_OUTPUT {
                let b = out[start + written];
                out.push(b);
                written += 1;
            }
        }
    }
    Ok(())
}

/// `BitCount` за CopyToken: `ceil(log2(pos))`, ограничен в `4..=12`.
///
/// Позиция ≤ 16 → 4; 17 → 5; 33 → 6; 4096 → 12.
fn copytoken_bit_count(pos: usize) -> u16 {
    if pos <= 16 {
        return 4;
    }
    // ceil(log2(pos)) = брой битове на (pos - 1)
    let v = (pos - 1) as u64;
    let bits = 64 - v.leading_zeros() as u16;
    bits.clamp(4, 12)
}

#[cfg(test)]
mod tests {
    use super::*;

    // ------------------------------------------------------------------
    // Помощни: строим валидни компресирани потоци (за round-trip тестове).
    // ------------------------------------------------------------------

    /// Строи CompressedChunk header за даден размер на тялото + флаг.
    fn chunk_header(body_len: usize, compressed: bool) -> [u8; 2] {
        // поле = (общ размер) - 3, където общ = 2 (header) + body_len
        let total = 2 + body_len;
        let field = (total - SIZE_BIAS) as u16 & SIZE_MASK;
        let h = if compressed {
            field | FLAG_COMPRESSED
        } else {
            field
        };
        h.to_le_bytes()
    }

    /// Кодира `data` като последователност от литерали (без copy token-и).
    fn encode_literals_only(data: &[u8]) -> Vec<u8> {
        let mut body = Vec::new();
        for group in data.chunks(8) {
            body.push(0x00); // FlagByte: всички битове 0 → литерали
            body.extend_from_slice(group);
        }
        body
    }

    // ------------------------------------------------------------------
    // Тестове
    // ------------------------------------------------------------------

    #[test]
    fn decompress_empty_is_error() {
        assert!(decompress_vba(&[]).is_err());
    }

    #[test]
    fn decompress_bad_signature_is_error() {
        assert!(decompress_vba(&[0x02, 0x00, 0x00]).is_err());
    }

    #[test]
    fn signature_only_is_empty_ok() {
        assert_eq!(decompress_vba(&[0x01]).unwrap(), Vec::<u8>::new());
    }

    #[test]
    fn bit_count_matches_spec() {
        // Стойности от MS-OVBA §2.4.1.3.19.1
        assert_eq!(copytoken_bit_count(0), 4);
        assert_eq!(copytoken_bit_count(1), 4);
        assert_eq!(copytoken_bit_count(15), 4);
        assert_eq!(copytoken_bit_count(16), 4);
        assert_eq!(copytoken_bit_count(17), 5);
        assert_eq!(copytoken_bit_count(32), 5);
        assert_eq!(copytoken_bit_count(33), 6);
        assert_eq!(copytoken_bit_count(4096), 12);
    }

    #[test]
    fn raw_uncompressed_chunk() {
        let payload = b"Hello, un-compressed chunk!";
        let mut data = vec![SIGNATURE];
        data.extend_from_slice(&chunk_header(payload.len(), false));
        data.extend_from_slice(payload);
        assert_eq!(decompress_vba(&data).unwrap(), payload.to_vec());
    }

    #[test]
    fn compressed_literals_only() {
        let payload = b"ABCDEFGHIJ";
        let body = encode_literals_only(payload);
        let mut data = vec![SIGNATURE];
        data.extend_from_slice(&chunk_header(body.len(), true));
        data.extend_from_slice(&body);
        assert_eq!(decompress_vba(&data).unwrap(), payload.to_vec());
    }

    #[test]
    fn compressed_with_copy_token() {
        // "abcabcabc" = 'a','b','c' + copy(offset=3, length=6)
        let token: u16 = (2 << 12) | 3;
        let mut body = Vec::new();
        body.push(0b0000_1000); // бит 3 = copy
        body.extend_from_slice(b"abc");
        body.extend_from_slice(&token.to_le_bytes());

        let mut data = vec![SIGNATURE];
        data.extend_from_slice(&chunk_header(body.len(), true));
        data.extend_from_slice(&body);
        assert_eq!(decompress_vba(&data).unwrap(), b"abcabcabc".to_vec());
    }

    #[test]
    fn overlapping_copy_repeats_pattern() {
        // "a" + copy(offset=1, length=7) → "aaaaaaaa"
        let token: u16 = 4; // offset поле 0 → 1, length поле 4 → 7
        let mut body = Vec::new();
        body.push(0b0000_0010); // бит 1 = copy
        body.push(b'a');
        body.extend_from_slice(&token.to_le_bytes());

        let mut data = vec![SIGNATURE];
        data.extend_from_slice(&chunk_header(body.len(), true));
        data.extend_from_slice(&body);
        assert_eq!(decompress_vba(&data).unwrap(), b"aaaaaaaa".to_vec());
    }

    #[test]
    fn multi_chunk_concatenates() {
        let p1 = b"first chunk ";
        let p2 = b"second chunk";
        let b1 = encode_literals_only(p1);
        let b2 = encode_literals_only(p2);

        let mut data = vec![SIGNATURE];
        data.extend_from_slice(&chunk_header(b1.len(), true));
        data.extend_from_slice(&b1);
        data.extend_from_slice(&chunk_header(b2.len(), true));
        data.extend_from_slice(&b2);

        let mut expected = p1.to_vec();
        expected.extend_from_slice(p2);
        assert_eq!(decompress_vba(&data).unwrap(), expected);
    }

    #[test]
    fn invalid_offset_is_error() {
        let token: u16 = 5 << 12; // offset поле 5 → offset 6
        let mut body = Vec::new();
        body.push(0b0000_0001); // copy веднага (позиция 0)
        body.extend_from_slice(&token.to_le_bytes());

        let mut data = vec![SIGNATURE];
        data.extend_from_slice(&chunk_header(body.len(), true));
        data.extend_from_slice(&body);
        assert!(decompress_vba(&data).is_err());
    }

    #[test]
    fn long_text_roundtrip_across_chunks() {
        // Много chunk-ове → проверява залепването и лимита от 4096 байта изход.
        //
        // Внимание: `CompressedChunkSize` е 12-битово поле = макс. общ размер
        // 4098 байта, значи тялото трябва да е < 4096. Ползваме по-малки chunk-ове.
        const BODY: usize = 1000;
        let total = BODY * 5;
        let big: Vec<u8> = (0..total).map(|i| (b'a' + (i % 26) as u8) as u8).collect();

        let mut data = vec![SIGNATURE];
        for slice in big.chunks(BODY) {
            let body = encode_literals_only(slice);
            assert!(body.len() < CHUNK_MAX_OUTPUT, "the body must be < 4096");
            data.extend_from_slice(&chunk_header(body.len(), true));
            data.extend_from_slice(&body);
        }
        let out = decompress_vba(&data).unwrap();
        // Padding-ът на последната група (ако има) се игнорира при сравнението.
        assert_eq!(out, big);
    }
}
