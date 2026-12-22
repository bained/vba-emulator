//! Четене на VBA код от `.xlsm`/`.xlsb` файлове.
//!
//! `.xlsm` е ZIP; вътре има `xl/vbaProject.bin`, който е **OLE Compound File
//! Binary** ([MS-CFB]) с потоци за VBA модули ([MS-OVBA]).
//!
//! Този модул имплементира **без зависимости**:
//! - минимален CFB reader (header, FAT, miniFAT, directory entries);
//! - `dir` stream парсер, който дава имената на модулите и разположението им;
//! - MS-OVBA "Compressed Container" decompressor (`0x01` header + chunks).
//!
//! API: [`extract_modules`] приема пътя до `.xlsx`/`.xlsm` и връща
//! `Vec<ExtractedModule { name, kind, source }>`.
//!
//! Ако `.xlsm` не е наистина ZIP/OLE (напр. тестов `.vba` файл), функцията
//! връща грешка — интерпретаторът просто ще пропусне това.

pub mod cfb;
pub mod codepage;
pub mod compress;
pub mod dir_stream;
pub mod ole;

pub use codepage::{by_id as codepage_by_id, name_of as codepage_name, Codec};
pub use dir_stream::{ModuleInfo, ModuleKind};
pub use ole::{extract_modules, ExtractedModule};
