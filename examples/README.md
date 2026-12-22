# Examples

Working VBA examples, verified with the emulator. Each one is
**self-contained** — copy it and it runs.

```bash
# run any example
vba-emulator examples/01-basics/hello.vba Main

# check it before running
vba-emulator --lint examples/03-arrays/sort_by_column.vba
```

**New to all this?** Start with [`docs/tutorial.html`](../docs/tutorial.html) —
a step-by-step walkthrough from "what is this" to "paste it into Excel".

Two examples are not standalone and say so in their header:

| File | Needs |
|---|---|
| `04-oop/class_driver.vba` | `examples/04-oop/class_demo.cls` — a class module is a second file |
| `05-real/*.vba` | a real `.xlsx` workbook with formulas or data |

Everything else runs with no arguments beyond the file name.

---

## 01-basics — language fundamentals

| File | Shows |
|---|---|
| `hello.vba` | `Sub`, `Function`, `Debug.Print`, a `For` loop |
| `dates.vba` | `VbaValue::Date`, `DateAdd`, `DateDiff`, `Format` with dates |
| `matrix_2d.vba` | 2D arrays: `ReDim`, `LBound`/`UBound` with a dimension |
| `how_real_code_is_written.vba` | Constructs from a **real** project (47 modules): `Set d(k) = obj`, `d(k) = v`, `Like` wildcards, `&H` hex, `100#`, `version`/`step` as names |

## 02-files — file I/O

**Measured against real Excel 16.0** — the semantics match 1:1.

| File | Shows |
|---|---|
| `file_io.vba` | `Open`/`Print #`/`Write #`/`Line Input` — the basics |
| `file_len.vba` | `FileLen`, `LOF`, `Dir`; `Print #` always appends CRLF |
| `file_binary.vba` | `Get #`/`Put #` — `Long`=4 bytes, `Double`=8, `Boolean`=2 |
| `file_binary_open.vba` | `Open For Binary` does **not** truncate (unlike `Output`) |
| `file_eof.vba` | `EOF` semantics: when it is `True`, empty lines |
| `file_input.vba` | `Input #` reads a **stream of values**, not lines |
| `file_kill.vba` | `Kill` — `Err 53` when missing, **`Err 55` when open** |
| `environ_temp.vba` | `Environ("TEMP")` for paths (redirected to the sandbox) |

## 03-arrays — algorithms

| File | Shows |
|---|---|
| `sort_by_column.vba` | **Quick sort by the n-th column** — recursion, 2D arrays. Returns a **new** array instead of mutating through `ByRef` |

## 04-oop — classes and types

| File | Shows |
|---|---|
| `class_demo.cls` | A class with `Property Get/Let`, private state |
| `class_driver.vba` | A driver that uses the class |
| `udt_enum.vba` | `Type … End Type` (UDT), `Enum`, nested UDTs |

## 05-real — real-world code with Excel

| File | Shows |
|---|---|
| `formula_cache.vba` | Cached formula values in `Range.Value` (marker `#STALE!`) |
| `tax_from_xlsx.vba` | Read from `.xlsx`, compute, write back |

> These two need a workbook to run; they demonstrate the object model, they are
> not self-contained tests.

---

## `*.rs` — tools (not examples)

| File | What it does |
|---|---|
| `codepage_probe.rs` | Diagnoses `PROJECTCODEPAGE` in a real `.xlsm` |
| `dump_xlsm.rs` | Extracts VBA modules from `.xlsm` |
| `inspect_vba.rs` | Inspects `vbaProject.bin` |
| `parse_one.rs` | Parses one module (for debugging) |
| `parse_report.rs` | Parses a whole directory and groups errors |
| `scan_missing.rs` | Finds unsupported constructs in real code |

---

## Known limitations (see `HANDOVER.md`)

| Limitation | Workaround |
|---|---|
| **`ByRef` assignment of a whole variable** | `Sub S(ByRef a): a = new` does **not** propagate. Return a new value instead (see `sort_by_column.vba`) |
| Element mutation (`a(i) = x`) | ✅ works (shared `Rc<RefCell>`) |
| `WorksheetFunction.*` | ❌ not supported (Excel COM) |
| `Input #` with quotes | VBA does not understand them — our behaviour is the **same** as Excel |

## Rules for examples

1. **Every example runs** — verified with `cargo run`
2. **Every example has a comment** saying what it shows (not just code)
3. **Every example is self-contained** — no external dependencies
4. **`--lint` is clean** — otherwise it does not belong here

