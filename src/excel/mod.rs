//! Excel обектен модел: четене на `.xlsx` и `Range`/`Cells`/`Worksheets`.
//!
//! `.xlsx` е ZIP архив с:
//! - `xl/workbook.xml` — имената и подредбата на листовете + rels;
//! - `xl/_rels/workbook.xml.rels` — съответствие лист → `xl/worksheets/sheetN.xml`;
//! - `xl/sharedStrings.xml` — споделени низове (клетките ги реферират по индекс);
//! - `xl/worksheets/sheetN.xml` — самите клетки (`<c r="A1"><v>..</v></c>`).
//!
//! Този модул е **изолиран** от интерпретатора: дава само данни (`Workbook`).
//! Интеграцията с `Interp` е в `interp.rs` (виж `ExcelRegistry`).

pub mod glue;
pub mod model;
pub mod xlsx;
pub mod zip;

pub use glue::ExcelState;
pub use model::{Cell, Workbook, Worksheet};
pub use xlsx::read_xlsx;
