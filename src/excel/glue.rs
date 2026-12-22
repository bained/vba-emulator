//! Мост между интерпретатора и Excel модела.
//!
//! Тук живее логиката за `Range("A1")`, `Cells(r,c)`, `Worksheets("S")`,
//! `.Value`, `.Value2`, `.Text`, `.Formula`, `UsedRange`, `.Rows.Count` и т.н.
//! `interp.rs` само диспечерства към тези функции — така Excel кодът остава
//! изолиран и `builtins.rs`/`objects.rs` не растат.

use crate::error::{VbaError, VbaResult};
use crate::objects::{ExcelRef, VbaObject};
use crate::value::VbaValue;

use super::model::{make_addr, parse_addr, Cell, Workbook};

/// Държи заредените workbook-и и активния.
#[derive(Debug, Default)]
pub struct ExcelState {
    pub workbooks: Vec<Workbook>,
    /// Индекс на активния workbook (0, ако има поне един).
    pub active: usize,
}

impl ExcelState {
    pub fn is_empty(&self) -> bool {
        self.workbooks.is_empty()
    }

    pub fn active_workbook(&self) -> VbaResult<&Workbook> {
        self.workbooks
            .get(self.active)
            .ok_or_else(|| VbaError::runtime("Excel: no open workbook"))
    }

    pub fn active_workbook_mut(&mut self) -> VbaResult<&mut Workbook> {
        let i = self.active;
        self.workbooks
            .get_mut(i)
            .ok_or_else(|| VbaError::runtime("Excel: no open workbook"))
    }

    pub fn add(&mut self, wb: Workbook) -> usize {
        self.workbooks.push(wb);
        self.workbooks.len() - 1
    }
}

// ---------------------------------------------------------------------------
// Конструктори на обекти
// ---------------------------------------------------------------------------

/// `Worksheets("Name")` / `Sheets("Name")` / `Worksheets(1)`.
pub fn make_worksheet(state: &ExcelState, args: &[VbaValue]) -> VbaResult<VbaObject> {
    let wb = state.active_workbook()?;
    let arg = args
        .first()
        .ok_or_else(|| VbaError::runtime("Worksheets: missing name or index"))?;
    let sheet = resolve_sheet_name(wb, arg)?;
    Ok(VbaObject::new_excel(
        "Worksheet",
        ExcelRef::Worksheet {
            book: state.active,
            sheet,
        },
    ))
}

/// `Range("A1")`, `Range("A1:C5")`, `Range("A1:B2").Value`.
pub fn make_range(state: &ExcelState, args: &[VbaValue]) -> VbaResult<VbaObject> {
    let addr = args
        .first()
        .map(|v| v.as_string())
        .ok_or_else(|| VbaError::runtime("Range: missing address"))?;
    let addr = normalize_address(&addr)?;
    let sheet = active_sheet_name(state)?;
    Ok(VbaObject::new_excel(
        "Range",
        ExcelRef::Range {
            book: state.active,
            sheet,
            address: addr,
        },
    ))
}

/// `Cells(row, col)`.
pub fn make_cells(state: &ExcelState, args: &[VbaValue]) -> VbaResult<VbaObject> {
    if args.len() < 2 {
        return Err(VbaError::runtime("Cells: row and column required"));
    }
    let row = args[0].as_int().unwrap_or(0);
    let col = args[1].as_int().unwrap_or(0);
    if row < 1 || col < 1 {
        return Err(VbaError::runtime(format!(
            "Cells({}, {}): row/column must be >= 1",
            row, col
        )));
    }
    let sheet = active_sheet_name(state)?;
    Ok(VbaObject::new_excel(
        "Range",
        ExcelRef::Range {
            book: state.active,
            sheet,
            address: make_addr(row, col),
        },
    ))
}

/// Първият лист на активния workbook (за `Range`/`Cells` без лист).
pub fn active_sheet_name(state: &ExcelState) -> VbaResult<String> {
    let wb = state.active_workbook()?;
    wb.sheets
        .first()
        .map(|s| s.name.clone())
        .ok_or_else(|| VbaError::runtime("Excel: the workbook has no sheets"))
}

/// Име на лист по низ или индекс.
pub fn resolve_sheet_name(wb: &Workbook, arg: &VbaValue) -> VbaResult<String> {
    match arg {
        VbaValue::Str(name) => wb
            .sheet(name)
            .map(|s| s.name.clone())
            .ok_or_else(|| VbaError::runtime(format!("Worksheets: no sheet '{}'", name))),
        VbaValue::Int(n) => wb
            .sheet_by_index(*n)
            .map(|s| s.name.clone())
            .ok_or_else(|| VbaError::runtime(format!("Worksheets({}): no such sheet", n))),
        other => {
            // Число като Float
            if let Some(n) = other.as_int() {
                return wb
                    .sheet_by_index(n)
                    .map(|s| s.name.clone())
                    .ok_or_else(|| VbaError::runtime(format!("Worksheets({}): no sheet", n)));
            }
            Err(VbaError::runtime("Worksheets: expected a name or an index"))
        }
    }
}

// ---------------------------------------------------------------------------
// Четене и запис на стойности
// ---------------------------------------------------------------------------

/// Границите на диапазон: `(r1, c1, r2, c2)`.
pub fn range_bounds(address: &str) -> VbaResult<(i64, i64, i64, i64)> {
    if let Some((a, b)) = address.split_once(':') {
        let (r1, c1) = parse_addr(a)
            .ok_or_else(|| VbaError::runtime(format!("Range: invalid address '{}'", a)))?;
        let (r2, c2) = parse_addr(b)
            .ok_or_else(|| VbaError::runtime(format!("Range: invalid address '{}'", b)))?;
        Ok((r1.min(r2), c1.min(c2), r1.max(r2), c1.max(c2)))
    } else {
        let (r, c) = parse_addr(address)
            .ok_or_else(|| VbaError::runtime(format!("Range: invalid address '{}'", address)))?;
        Ok((r, c, r, c))
    }
}

fn range_parts(r: &ExcelRef) -> VbaResult<(usize, String, String)> {
    match r {
        ExcelRef::Range {
            book,
            sheet,
            address,
        } => Ok((*book, sheet.clone(), address.clone())),
        _ => Err(VbaError::runtime("the object is not a Range")),
    }
}

/// Чете `.Value` на Range.
///
/// - единична клетка → стойността (`Empty` ако е празна);
/// - диапазон → **2D масив** (1-based), както в VBA.
pub fn read_range_value(state: &ExcelState, r: &ExcelRef) -> VbaResult<VbaValue> {
    let (book, sheet, address) = range_parts(r)?;
    let wb = state
        .workbooks
        .get(book)
        .ok_or_else(|| VbaError::runtime("Value: invalid workbook"))?;
    let ws = wb
        .sheet(&sheet)
        .ok_or_else(|| VbaError::runtime(format!("Value: no sheet '{}'", sheet)))?;

    let (r1, c1, r2, c2) = range_bounds(&address)?;
    if r1 == r2 && c1 == c2 {
        return Ok(ws.get_cell(&make_addr(r1, c1)).vba_value());
    }

    let rows = r2 - r1 + 1;
    let cols = c2 - c1 + 1;
    let mut data = crate::value::VbaArrayData::new_2d(1, rows, 1, cols);
    for (i, row) in (r1..=r2).enumerate() {
        for (j, col) in (c1..=c2).enumerate() {
            let v = ws.get_cell(&make_addr(row, col)).vba_value();
            data.set2(i as i64 + 1, j as i64 + 1, v).ok();
        }
    }
    Ok(VbaValue::Array(std::rc::Rc::new(std::cell::RefCell::new(
        data,
    ))))
}

/// Чете `.Formula` / `.Text` на Range (само единична клетка).
pub fn read_range_text(state: &ExcelState, r: &ExcelRef, formula: bool) -> VbaResult<VbaValue> {
    let (book, sheet, address) = range_parts(r)?;
    let wb = state
        .workbooks
        .get(book)
        .ok_or_else(|| VbaError::runtime("invalid workbook"))?;
    let ws = wb
        .sheet(&sheet)
        .ok_or_else(|| VbaError::runtime(format!("no sheet '{}'", sheet)))?;
    let (r1, c1, r2, c2) = range_bounds(&address)?;
    if r1 != r2 || c1 != c2 {
        return Err(VbaError::runtime(
            "Formula/Text: only supported for a single cell",
        ));
    }
    let cell = ws.get_cell(&make_addr(r1, c1));
    if formula {
        Ok(VbaValue::Str(
            cell.formula.clone().unwrap_or_else(|| cell.display()),
        ))
    } else {
        Ok(VbaValue::Str(cell.display()))
    }
}

/// Записва `.Value = x` на Range (скалар или 2D масив).
pub fn write_range_value(state: &mut ExcelState, r: &ExcelRef, v: VbaValue) -> VbaResult<()> {
    let (book, sheet, address) = range_parts(r)?;
    let wb = state
        .workbooks
        .get_mut(book)
        .ok_or_else(|| VbaError::runtime("Value = : invalid workbook"))?;
    let ws = wb
        .sheet_mut(&sheet)
        .ok_or_else(|| VbaError::runtime(format!("Value = : no sheet '{}'", sheet)))?;

    let (r1, c1, r2, c2) = range_bounds(&address)?;
    let put = |ws: &mut super::model::Worksheet, row: i64, col: i64, val: VbaValue| {
        let addr = make_addr(row, col);
        ws.set_cell(
            &addr,
            Cell {
                value: if matches!(val, VbaValue::Empty) {
                    None
                } else {
                    Some(val)
                },
                formula: None,
                cached_is_stale: false,
            },
        );
        // ВАЖНО: кешираните стойности на формулите, които реферират тази
        // клетка, вече са невалидни. Без това `.Value` връща старо число —
        // тиха грешка, която се открива месеци по-късно.
        ws.invalidate_formulas_depending_on(&addr);
    };

    if r1 == r2 && c1 == c2 {
        put(ws, r1, c1, v);
        return Ok(());
    }

    match v {
        VbaValue::Array(arr) => {
            let data = arr.borrow();
            for i in 0..(r2 - r1 + 1) {
                for j in 0..(c2 - c1 + 1) {
                    let val = data.get2(i + 1, j + 1).cloned().unwrap_or(VbaValue::Empty);
                    put(ws, r1 + i, c1 + j, val);
                }
            }
        }
        scalar => {
            for row in r1..=r2 {
                for col in c1..=c2 {
                    put(ws, row, col, scalar.clone());
                }
            }
        }
    }
    Ok(())
}

/// Размерите на диапазон (или на целия лист за `Worksheet`): `(rows, cols)`.
pub fn range_size(state: &ExcelState, r: &ExcelRef) -> VbaResult<(i64, i64)> {
    match r {
        ExcelRef::Range { address, .. } => {
            let (r1, c1, r2, c2) = range_bounds(address)?;
            Ok((r2 - r1 + 1, c2 - c1 + 1))
        }
        ExcelRef::Worksheet { book, sheet } => {
            let wb = state
                .workbooks
                .get(*book)
                .ok_or_else(|| VbaError::runtime("invalid workbook"))?;
            let ws = wb
                .sheet(sheet)
                .ok_or_else(|| VbaError::runtime(format!("no sheet '{}'", sheet)))?;
            Ok((ws.max_row.max(0), ws.max_col.max(0)))
        }
    }
}

/// `Worksheet.UsedRange` / `Range.UsedRange` → Range обект с реалния обхват.
pub fn used_range(state: &ExcelState, r: &ExcelRef) -> VbaResult<VbaObject> {
    let (book, sheet, addr) = match r {
        ExcelRef::Worksheet { book, sheet } => (*book, sheet.clone(), None),
        ExcelRef::Range {
            book,
            sheet,
            address,
        } => (*book, sheet.clone(), Some(address.clone())),
    };
    let wb = state
        .workbooks
        .get(book)
        .ok_or_else(|| VbaError::runtime("invalid workbook"))?;
    let ws = wb
        .sheet(&sheet)
        .ok_or_else(|| VbaError::runtime(format!("no sheet '{}'", sheet)))?;
    let new_addr = if ws.max_row == 0 || ws.max_col == 0 {
        addr.unwrap_or_else(|| "A1".to_string())
    } else {
        format!("A1:{}", make_addr(ws.max_row, ws.max_col))
    };
    Ok(VbaObject::new_excel(
        "Range",
        ExcelRef::Range {
            book,
            sheet,
            address: new_addr,
        },
    ))
}

/// Нормализира адрес: `"a1"` → `"A1"`, `"A1:B2"` → `"A1:B2"`.
fn normalize_address(addr: &str) -> VbaResult<String> {
    let addr = addr.trim();
    let (r1, c1, r2, c2) = range_bounds(addr)?;
    if r1 == r2 && c1 == c2 {
        Ok(make_addr(r1, c1))
    } else {
        Ok(format!("{}:{}", make_addr(r1, c1), make_addr(r2, c2)))
    }
}
