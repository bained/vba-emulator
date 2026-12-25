# Changelog

All notable changes to this project. Format based on
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/);
versioning follows [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

Every bug below was found by running VBA through the emulator and
comparing the result with **real Excel 16.0 via COM**. None was inferred
from reading the code. The test that locks each fix lives in
`tests/doc_bugs.rs` and is named after the bug number.

---

## [1.0.8] — 2026-12-25

**Two real bugs found by the accounting project (`Investicii/T212`): the
linter could *panic* on non-ASCII input, and a local variable lost to a
same-named function from another module.** Both reproduced here before
fixing, against **real Excel 16.0** semantics.

### Fixed — `--lint` panicked on UTF-8 BOM, Cyrillic identifiers and `İ`

```
thread 'main' panicked at src/lint.rs:780:17:
start byte index 1 is not a char boundary; it is inside '\u{feff}'
```

`find_len_numeric_literal` and `has_literal_div_zero` mixed **byte** indices
(from `code.as_bytes()`) with **string slicing** into `to_lowercase()`. Lower
casing does not preserve length — `İ` (2 bytes) becomes `i` + a combining dot
(3 bytes) — so the index could land inside a UTF-8 character and the slice
panicked.

Measured over 13 inputs: **4 panics before, 0 after**. The real triggers were
ordinary: a file saved with a BOM (`Set-Content -Encoding utf8` in PowerShell
5.1), a **Cyrillic identifier** (`Dim дата As String`) and any string with
`İ`. Both scans now work on `char_indices()`, and `eq_ignore_ascii_case` keeps
`Len`/`Mod` detection exact.

**A BOM is now a clear diagnostic, not a crash or a cryptic lexer error:**

```
ERROR BOM (line 1): the file starts with a UTF-8 BOM (EF BB BF). VBA modules must
not … Save as UTF-8 **without** BOM (PowerShell 5.1 `Set-Content -Encoding utf8`
adds one - use -Encoding utf8NoBOM or the editor).
```

It is printed **before** the parse error, because it *is* the cause.

### Fixed — a local variable must shadow a function from another module

```vb
' modDecoy.bas
Public Function Hdr() As String : Hdr = "WHOLE HEADER" : End Function
' modTest.bas
Dim hdr As Variant
hdr = Array("Alpha", "Beta", "Gamma")
Debug.Print hdr(0)      ' 1.0.7: "WHOLE HEADER"  ❌   now: "Alpha" ✅
```

In `Expr::Call`, the procedure lookup ran **before** the local-array lookup,
so a function of the same name in *any* module won over the caller's own
variable — silently, with a plausible value. In T212 this turned a 27-column
header into `ColCount = 1` (`Tests_Tax.bas` defines `Private Function Hdr()`,
`modCsvMerge.bas` has `Dim hdr As Variant`).

Now a name that exists **in scope** is resolved as a value (array → element,
object → `.Item`) *before* any procedure lookup. `Foo(1)` is still a call when
there is no variable `Foo`.

### Not a bug

- **L1 false positive in `modUi.bas`** (T212) does **not** reproduce on 1.0.7
  or 1.0.8: `--lint vba/src/modUi.bas` → exit 0. Their own note says the same
  ("НЕ СЕ ПОЯВЯВА"). No code change was made for it.

### Tests

**640 → 643:** `bug_bom_file_does_not_panic_the_linter`,
`bug_non_ascii_input_does_not_panic_the_linter` (Cyrillic identifier, `İ`,
Cyrillic comment, BOM+non-ASCII),
`bug_l11_and_l3_still_fire_on_ascii` (the rewrite must not lose L3/L11), and
`r28_local_variable_shadows_a_foreign_function` end-to-end through the binary
(with and without the decoy module).

---

## [1.0.7] — 2026-12-24

**`1.0.6` fixed only half of R22, and L13 could not see other modules at all.**
Both found by the accounting project (`Investicii/T212`) with runnable
repros, measured against **real Excel 16.0**.

> ⚠️ **I was wrong in `1.0.6`.** Its `_FIXED.md` said explicit `Empty` was
> "covered in statements, expressions, member calls and `With`-relative
> calls". Measured: only the **statement** path was. The eight
> expression-side argument lists still used `parse_expr`, so
> `x = Two(Empty, 0)` kept reporting L13. That claim is corrected here.

### Fixed — R22, the other half (`Empty` in an **expression**)

```vb
Call Two(Empty, 0)     ' ✅ fixed in 1.0.6
x = Two(Empty, 0)      ' ❌ still L13 in 1.0.6  → ✅ fixed here
```

All **15** argument-list sites (7 statement + 8 expression, including
`expr_after_name`, member calls, `With`-relative calls and the
`obj.Item(k) = v` path) now go through `parse_call_arg_here`.

### Fixed — R23: L13 did not resolve calls across modules

```vb
' modA.bas
Public Function Victim(ByVal a As Variant, ByVal b As Long) As Long
' modB.bas
Public Function Caller() As Long : Caller = Victim(1) : End Function

$ vba-emulator --lint modA.bas modB.bas    # 1.0.6: exit 0, nothing
                                            # now:   ERROR L13 (line …)  < modB.bas
```

`--lint` checked each file in isolation, so a call to a procedure defined in
**another module** was never resolved — the mirror of bug **B16** (the
runtime needed the project-wide `procedures` table; so does the lint). The
CLI now parses every file once, collects the project's procedures and passes
the *other* modules' to L13. The message says when the definition lives
elsewhere:

```
ERROR L13 (line 4): `Victim` is called without required parameter(s) `b` …
In `Caller2`. Its definition is in another module of this project.  < modB.bas
```

`--lint --project <dir>` is covered by the same fix (**R24** was only a
symptom of R23, as T212 correctly noted).

### Changed — output format with several files (R25)

The file name used to be a **prefix** (`file: ERROR L13 …`), so
`grep -E '^ERROR'` — the way T212's `lint-all.sh` counts problems — saw
nothing. Every issue line now **starts** with the level and the file is
appended:

```
ERROR L13 (line 4): …  < modB.bas
```

Single-file output is unchanged. Line numbers, codes and messages are
unchanged, so `grep 'line [0-9]*'` and friends keep working.

### Tests

**637 → 640.** New: `r22_explicit_empty_in_an_expression_is_not_missing`,
`r23_cross_module_missing_argument_is_reported` (unit + end-to-end, which
also locks the R25 output format), `r23_cross_module_explicit_empty_is_not_reported`.

---

## [1.0.6] — 2026-12-24

**One false positive in L13 fixed** — a patch, because `1.0.5` could reject
valid code. Reported by the accounting project (`Investicii/T212`) as
**R22**, measured against **real Excel 16.0** the same day.

### Fixed — `Empty` as a passed argument was treated as a missing one

```vb
Private Sub Two(ByVal a As Variant, ByVal b As Long)
End Sub

Two Empty, 0     ' ✅ legal: `Empty` goes into `a`, `0` into `b`
Two , 0          ' ❌ Argument not optional — a real gap
```

`1.0.5` reported L13 for `Two Empty, 0`. The cause was in the AST, not in
the rule: a **blank position** (`Two , 0`) and an **explicitly written
`Empty`** both became `Expr::Empty`, so the linter could not tell them
apart. Explicit `Empty` in an argument list is now `Expr::ExplicitEmpty`
(same value at runtime) and counts as a passed argument.

In T212 this was one call — `Tax_DividendsSummary(Empty, 0)` — and it made
their `--lint` gate fail on code Excel compiles and runs correctly.

Real gaps keep being reported: `Two , 0`, `Two 1,`, `Two 1`,
`Two b:=0` are all still L13 (locked by tests on both sides).

**Tests: 632 → 637.**

---

## [1.0.5] — 2026-12-24

**One new lint rule (L13), a wider L1, and three silent argument bugs
fixed.** Measured against **real Excel 16.0** (2026-12-24), not inferred.

> ⚠️ **`--lint` reports more.** A module that passed `--lint` with exit `0`
> before can now exit `1`. This is the point — those modules do **not**
> compile in Excel — but a CI job that runs `vba-emulator --lint file.vba`
> will notice. Every new report is a case Excel truly refuses.

### Added

- **L13 — `Argument not optional`.** A call that leaves a **required**
  parameter without a value is a compile error in Excel. The check is per
  **position**: `Two 1, 2` against `Sub Two(a, b, c)` is an error, and so is
  `Two , 2` (a blank position is not a value). `Optional` (with or without
  `= default`) and `ParamArray` parameters do not count as required.
  Every form is checked: `Two 1`, `x = Two(1)`, `If Two(1) Then`, inside
  `With`/`For`/`Select Case`. The report carries the statement's line.
  Member calls (`obj.Method x`), array indexing (`arr(i)` when `arr` is an
  array), `Property Get` reads, calls to procedures of **other** modules and
  named arguments the procedure does not declare are deliberately left
  alone — a false positive would break `--lint` for code Excel compiles.
- `tests/lint_missing_args.rs` — end-to-end guard: macro-shaped code must
  stay silent and exit `0`; genuinely missing arguments must be reported on
  the exact line.
- Lines in the AST where a diagnostic needs them: `CallStmt.line`,
  `Assign.line`, `If.line`, `ProcedureDef.line`.

### Fixed

- **`Foo(b:=2)` passed the value to the first parameter.** The named argument
  name was dropped at parse time, so `2` became `a` instead of `b` — a wrong
  result, silently. Named arguments now keep their name (`Expr::Named`) and
  the value is evaluated exactly as before.
- **`Foo a, , c` shifted the later arguments.** A blank position collapsed,
  so `c` arrived as the second argument and the third parameter got `Empty`.
  Blank positions are preserved now (`Foo a, , c` keeps `c` in third place).
- `Foo 1,` (trailing comma) used to be a parse error
  (`unexpected token in expression: Newline`); it is now a blank last
  argument.
- **`Public Sub Late()` after `End Sub` was swallowed** as a module-level
  field, so the declaration disappeared and the lint could not see it. It is
  parsed as a procedure again.

### Changed — L1 reaches further

`Dim` / `Const` / `Public` / `Private` **after** a procedure is now an L1
error, like `Type` / `Enum` already were:

```vb
Sub Main()
End Sub

Public Const LATE_CONST As Long = 27   ' ❌ Excel: "Only comments may appear after End Sub"
```

Excel fails to compile such a module — and the only symptom was a **modal
dialog** when the workbook opened, which COM cannot see (the process looks
like it "hangs"). The emulator used to run it and `--lint` said OK.

Both rules come from an accounting project (`Investicii/T212`): **R18** and
**R19** of its emulator-bug list are now caught by `--lint` instead of local
shell checks. That project's `--lint` gate therefore starts failing on code
it used to accept — by design, because Excel rejects that code. (One such
case turned out to be a false positive and was fixed in `1.0.6`.)

**Tests: 609 → 632** (all green), `cargo fmt --check` clean.

---

## [1.0.4] — 2026-12-23

**One real bug**, found while triaging a list of "traps" from the
accounting project. Measured against **real Excel 16.0**, not inferred.

### Fixed — a number with a date format

Excel formats by the **format**, not by the variable's type:

```vba
Dim d As Date
d = DateSerial(2024, 3, 15)

Format$(CDbl(d), "yyyy-mm-dd")   ' Excel: 2024-03-15   emulator was: 45366
Format$(45366, "yyyy-mm-dd")     ' Excel: 2024-03-15   emulator was: 45366
Format$(45366, "d")              ' Excel: 15           emulator was: 45366
Format$(45366, "mm")             ' Excel: 03           emulator was: 45366
```

Why it matters: a date read from a cell, or converted with `CDbl`, is a
`Double`. Any report that formatted it showed the serial number.

The decision is now made by fact, not by guessing: `date::format_date_serial_checked`
returns `None` when the format has no date/time token.

⚠️ **Numeric formats stay numeric.** `"Standard"` contains a `d` and
`"Currency"` contains an `n`; treating every letter as a date token
produced `0ta018ar18` during development. `is_named_numeric_format`
excludes them, and a regression test locks it (`bug86_numeric_named_formats_are_not_dates`).

### Traps that turned out not to be bugs

The same report listed six more items. Measured against Excel 16.0, five
were **not** bugs (three were already fixed in 1.0.2/1.0.3):

| Report | Claim | Measured (Excel 16.0 and 1.0.4) |
|---|---|---|
| `.vba` as a module → `unknown procedure: Main` | bug | **works** — fixed by multi-module in 1.0.2 |
| `Assert` cannot be a procedure name | trap | **correct** — it is a reserved word in Excel too |
| no `Xor` operator | bug | **wrong** — `5 Xor 3` is `6` in both |
| `CLng` overflows on `&HFFFFFFFF` | bug | **wrong** — `-1` in both (Long is signed) |
| `Double` loses precision above 2^53 | bug | **correct** — Excel behaves the same |
| `ReDim Preserve` only resizes the last dimension | bug | **correct** — same in Excel |

Recorded in `docs/ai/_FIXED.md` so the next session does not re-investigate.

### Tests

**610 tests, 0 failures** (was 606). Four new:
`bug86_format_number_with_date_format`, `bug86_single_letter_date_tokens`,
`bug86_numeric_named_formats_are_not_dates`, `bug86_date_typed_value_unchanged`.

### Documentation

- `docs/ai/builtins/strings/format.md` — a new section on a number with a
  date format, with the measured table.
- `docs/ai/_FIXED.md` — the v1.0.4 table and the "not a bug" list.

### Tooling

`scripts/excel-probe.sh` (new) runs a `.bas` probe against **real Excel**
via COM and returns the values — the only way to settle "does Excel do
this too?". Two lessons are baked into it:

- VBA escapes a quote by **doubling** it (`""`), never with a backslash.
  A stray `\"` is a syntax error, and Excel shows it as a **modal** dialog.
- A modal dialog blocks `Excel.Run` forever, so the script kills any
  leftover Excel first and again afterwards.

---

## [1.0.3] — 2026-12-23

**Three more bugs from the same accounting project**, reported against
1.0.2 with runnable repros. Two of them were *silent*, and one of those
made a test suite report green while testing nothing.

### Fixed — silent wrong behaviour

| Report | Before | After |
|---|---|---|
| **B16** | a module variable written through a call that goes **via another module** lost the write (`pass=1`, measured `0`) — an aggregator calling a test group from another module reported `TOTAL: 0 PASS, 0 FAIL`, exit `0` | `pass=2` |
| **B16** (root) | a bare `Sub` name on its own line, defined in **another module**, was read as a variable → **the call never happened**, no error | it is a call, as in Excel |

The cause was measured, not guessed: a `TRACE` showed the module variable
correctly defined in the global scope and **no** assignment at all. The
parser collects `known_subs` from **one file**, so a cross-module bare call
became `ExprStmt { Var("Inc") }` — reading a non-existent variable is
`Empty` and does nothing. The decision moved to the interpreter, where the
whole project is known; the parser stays module-local.

### Fixed — a feature that could not be used at all

| Report | Before | After |
|---|---|---|
| **B13** | `Property Get X` + `Property Let X` → `Ambiguous name detected` **and** lint L12. Every read/write property (the standard class design) failed to compile | one property with two accessors |

The duplicate check compared only the **name**. It now compares the kind,
in the interpreter (`ProcedureTable::add`) and in lint L12 (same file and
across the files of a project). Module-level `Property Get` also gained a
read path (`Total` → `Total::get`).

### Fixed — CLI

| Report | Before | After |
|---|---|---|
| **B14** | `--project <dir> <Procedure>` → `--project cannot be combined with file arguments`; only `Main` could run | runs that procedure |
| **B14** | `--project` over a folder of `.vba` files → `no .bas/.cls files found` | accepts `.bas`, `.cls` **and** `.vba` |

### Tests

**606 tests, 0 failures** (was 601). Five new regression tests:
`bug83_property_get_and_let_share_one_name`,
`bug83_two_subs_with_the_same_name_are_still_an_error`,
`bug84_module_state_survives_a_call_through_another_module`,
`bug84_bare_sub_name_from_another_module_is_a_call`,
`bug85_project_mode_accepts_a_procedure_name`.

`cargo fmt --check` is clean.

### Documentation

- `docs/ai/limits.md` §5b — the four new entries.
- `docs/ai/05-lint.md` — L12 compares the **kind**, so `Get`+`Let` is one
  property, not a duplicate.
- `docs/ai/_FIXED.md` — the v1.0.3 table, including the report number that
  turned out to be wrong (`pass=1`; measured `0`).

---

## [1.0.2] — 2026-12-23

**12 bugs from a real accounting project, all silently wrong before.** The
reports came with runnable repros: an Excel tax tool for the Bulgarian
Revenue Agency (~1500 lines of VBA, 97 tests) written against the
emulator. Four of the twelve produced a **wrong number with no error** —
the worst kind, because a report looks fine and is not.

The headline fix is `ByRef`: parameters now have **real reference
semantics**, which closes three of the reports at once (B01, B04, and the
"array disappears" class).

### Fixed — `ByRef` (B01, B04)

Before, `Env` stored values by copy, so every write inside a `Sub`
vanished. `ReDim` allocated a new array in the local copy, so the caller
kept the old (empty) one.

| Report | Before | After |
|---|---|---|
| B04 | `AddLot book, 10` left `Qty(book)` = `0` — **no error** | `10` |
| B04 | `AddOne a(2)` left the element unchanged | `a(2)=11` |
| B04 | `AddOne c.Total` left the class field unchanged | calls `Property Let` |
| B01 | `ReDim v(5)` in a `Sub` → `IsArray(one)` = `False` | `True`, `UBound` = `5` |
| B01 | 2D `ReDim` in a `Sub` → `Err 13` on `UBound` | `UBound(b,1)` = `3` |
| B01 | bare call `Fill rates` → `unknown procedure: rates` | `rates(0,1)=1.17` |

`ByVal` parameters and expressions (`AddOne n + 1`) still get a copy —
exactly as in Excel.

### Fixed — classes (B02, B03)

| Report | Before | After |
|---|---|---|
| B02 | `Set b = New CostBook` → `unsupported type (expected Collection/Dictionary)` | creates the instance |
| B03 | `Dim b As New CostBook` → `member_call on a non-object` | lazy instance on first use |
| B03 | a class method calling a **module** function → `member_call on a non-object` | works (one project, like Excel) |

`Dim x As New Cls` is now **lazy**: the object is created on the first
use of `x`, not on the `Dim` line — as in Excel.

### Fixed — diagnostics (B06, B07, B08)

| Report | Before | After |
|---|---|---|
| B06 | duplicate procedure names: the last one won **silently**, exit `0` | `Ambiguous name detected` (a compile error, as in Excel) |
| B07 | `Debug.Print` lines before a runtime error were lost by the CLI | printed before the error |
| B08 | `--lint` reported `OK` for duplicates | `ERROR L12` |

B06 cost real time in the reporting project: two modules each had
`Public Function RunAll()`; after concatenation the CSV tests never ran
and the report said `27 PASS`, exit `0`.

### Added

- **`Input$(n, #f)`** / `Input(n, #f)` (B05) — the canonical way to read a
  whole CSV. `txt = Input$(LOF(f), f)`. Previously `unknown procedure: Input$`.
- **Several modules per project** (B10):
  ```bash
  vba-emulator src/modFx.bas src/CostBook.cls src/main.bas
  vba-emulator --project src/                     # every .bas/.cls in src/
  ```
  A `VERSION 1.0 CLASS` file becomes a class module, `Attribute VB_Name`
  starts the next module, and a file with neither stays a single module —
  so existing single-file tests are unaffected.
- **Procedure arguments on the CLI** (B09):
  ```bash
  vba-emulator tests.bas RunGroup csv 2024        # a=csv b=2024
  ```
  Removes `too many arguments` and the need for one entry point per test
  group.
- **`--lint` accepts several files**, with `== <file> ==` headers. Duplicate
  procedure names are reported **only** between the files of one project,
  so two independent `.vba` files that each define `Sub Main` are not
  falsely flagged.
- **Lint rule L12** — duplicate procedure names (`Ambiguous name detected`).

### Internal

- `Env` scopes now hold `Slot = Rc<RefCell<VbaValue>>` instead of
  `VbaValue`. `assign` writes into the **slot**, which is what makes
  `ByRef`, `ReDim` and whole-variable assignment reach the caller. This
  reuses the mechanism already used for arrays — no new memory model.
- `ProcedureDef::param_byref` records `ByRef`/`ByVal` per parameter
  (default `ByRef`).
- `Decl::as_new` records `Dim x As New`.
- `ProcedureTable::duplicates` records repeated names instead of silently
  overwriting.
- `Interp::load_project` + `interp::split_modules` for multi-module input.

### Tests

**601 tests, 0 failures** (was 583). 18 new regression tests named
`bug74_*` … `bug82_*` in `tests/doc_bugs.rs` — each is the minimal repro
from the report with the value **Excel** gives.

### Documentation

- `docs/ai/limits.md` — new **§5b "No longer limits"**: what used to be
  broken and now works, so an AI does not avoid working features.
- `docs/ai/02-cli.md` — multi-module and CLI-argument forms.
- `docs/ai/05-lint.md` — L12 and multi-file lint.
- `docs/ai/_FIXED.md` — the v1.0.2 table with the measured evidence.
- `docs/ai/syntax/statements/_all.md`, `docs/ai/examples/array-sort.md` —
  the old "`ByRef` does not work" claim is replaced with the real table of
  what reaches the caller.

---

## [1.0.1] — 2026-12-23

**26 behavioural bugs fixed.** The headline is that several of them made
macros *silently* wrong — no error, no warning, just a different answer.

### Fixed — silent wrong answers

These are the dangerous ones: the code ran, produced a value, and the
value was wrong.

| Bug | Before | After |
|---|---|---|
| 49 | `MsgBox(..., vbYesNo)` always returned `1`, so `If MsgBox(...) = vbYes Then` was **never** true | returns the pressed-button code for the group |
| 50 | `ShellWait` returned `0` and set `Err 5` for any non-zero exit | the exit code **is** the value; `Err` stays `0` |
| 55 | `xlValue` was spelled `"xlavalue"` — it silently evaluated to `Empty` | `1` |
| 57 | `2 ^ 3 ^ 2` gave `64`; `-2 ^ 2` gave `4`; `Not 1 = 2` gave `False` | `512`; `-4`; `True` |
| 58 | `Erase` **destroyed** a fixed-size array (`IsArray` → `False`, `LBound` → `Err 13`) | elements reset, bounds kept — as Excel |
| 59 | a class method calling a sibling method **lost the write** | fields persist across the call |
| 60 | `d.Item(k) = v` on a Dictionary silently did **nothing** | writes the value |
| 61 | `Dictionary.Add` on an existing key raised no error | `Err 457` |
| 63 | `Dim s As Single` reported `Double` and printed the full `f64` tail | `TypeName` `Single`, `VarType` `4`, prints `0.1` |

### Fixed — crashes and wrong error numbers

| Bug | Before | After |
|---|---|---|
| 48 | `For i = ...` retyped a `Dim i As Long` to `Double`, so any function inspecting the argument's type took the wrong branch | the declared type is kept |
| 56 | `Weekday(d, vbUseSystem)` **crashed the run** — the emulator exported a constant that broke the function it was exported for | `6` |
| 1 | `Hex()` / `Oct()` were missing | implemented |
| 2 | `Val("&H10")` → `0` | `16`; `&O` too |
| 3 | `CInt(40000)` succeeded | `Err 6` overflow |
| 4 | wrong error numbers across the numeric conversions | `Err 5` / `Err 6` |
| 6 | `CBool("False")` → `True` | `False` |
| 7 | `&O17` literal did not parse | parses as `15` |
| 8 | `Exp(1000)` → `Infinity` | `Err 6` |
| 9 | `Replace` ignored `start` / `count` | honoured |
| 10 | `InStr(s, sub, cmp)` broke when `cmp` was passed | dispatches on argument **type** |
| 11 | `Split` ignored `limit` / `compare` | honoured |
| 12 | `InStrRev` ignored `start` | honoured |
| 13 | `Left(-1)` / `Right(-1)` returned a string | `Err 5` |
| 14 | `Mid(s, 0)` returned `s` | `Err 5` |
| 15 | `Len(Null)` → `0` | `Null` |
| 16 | `Chr(300)` worked | `Err 5` |
| 17 | `Asc("")` → `0` | `Err 5` |
| 18 | `1E+20` did not parse | scientific notation |

### Fixed — `GetAttr` and `Dir`

| Bug | Before | After |
|---|---|---|
| 36 | `GetAttr(file)` returned `0`; only directories got `16` | `32` (Archive), `33` if read-only, `16` for a directory, `Err 53` if missing |
| 37 | `Dir` was a stub | real directory listing: `split_pattern`, `glob_match` with backtracking, case-insensitive, sorted |

### Fixed — parser

- `:` after a **call** statement (`Err.Clear: …`, `Debug.Print "x": …`)
  was a parse error, and a label followed by same-line code ran only the
  label. Both now work.
- `d.Item(k) = v` — three separate parse paths were dropping the
  arguments.

### Added

- **`Environ(n)`** — the numeric form Microsoft's own documentation uses.
  It did not exist, so their example could never run.
- **All 127 `vb*` / `xl*` / `ad*` constants** are now verified to resolve;
  a guard test prints `IsEmpty(x)` for every one of them.
- **`docs/ai/` is complete**: 103 builtin pages, 7 constant pages,
  3 syntax pages, 7 verified example pages, and the four top-level guides
  `03-sandbox.md`, `04-shell.md`, `05-lint.md`, `06-objects.md`. Every
  code sample in them was executed against this binary.

### Changed

- `Shell` returns `Double`, not `Long` — Microsoft specifies a Variant
  (Double) task id.
- A declared `Single` keeps `f32` precision and prints 7 significant
  digits. `CSng(x)` still yields `Double`; treat it as documented.
- Lint output format is `SEVERITY CODE (line N): message`. Several
  messages are bilingual (EN + BG), because each quotes what Excel
  actually said when the behaviour was measured.

### Known differences (documented, not fixed)

Deliberate, locked by tests so the documentation cannot drift:

| Behaviour | Excel |
|---|---|
| `TypeName(Collection)` and `TypeName(Dictionary)` are `"Object"` | their own names |
| `Collection.Item` out of range → `Err 1` | `Err 9` |
| an unset object → `Err 1` | `Err 91` |
| `Dictionary.Remove(missing)` → `Err 1` | no-op |
| `Dictionary.CompareMode` accepted but ignored (always binary) | honoured |
| `d.Item(k)` **read** of a missing key does not add it | adds it |
| `Dim d As New Dictionary` fails on first use | works |
| `TypeName(5)` is `Long` | `Integer` |
| serial dates for 1900-01-01…1900-02-28 are 2…60 | 1…60 (Lotus bug) |
| `Dim q!` / `Dim m&` — type characters are dropped | `Single` / `Long` |

### Tests

**417 → 575.** The suite had been partly red since 1.0.0: a test in
`tests/shell.rs` still asserted the pre-fix `ShellWait` behaviour
(`exit 7` → `Err 5`) that this release changed. Running only the package
being edited hid it. Fixed.

---

## [1.0.0] — 2026-12-22

First public release: the language, file I/O, `.xlsm` extraction,
`.xlsx` reading/writing, `--lint` (L1–L11), and the `--sandbox` /
`--allow-shell` opt-ins.

[1.0.1]: https://github.com/bained/vba-emulator/compare/v1.0.0...v1.0.1
[1.0.0]: https://github.com/bained/vba-emulator/releases/tag/v1.0.0
