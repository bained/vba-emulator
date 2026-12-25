# Bugs found and fixed — v1.0.1 … v1.0.8

Every bug below was found by **executing** code against the binary and
comparing the result with real Excel — never inferred from reading the code.
The newest section is at the bottom; each one carries its measurement.

The goal of this project is to **mirror Excel**, not to be a more
forgiving language. Every bug below was a case where the emulator
disagreed with Excel.

| Version | What it fixed | Source of the report |
|---|---|---|
| v1.0.1 | 8 bugs found while writing `docs/ai/` | own examples, `tests/doc_bugs.rs` |
| v1.0.3 | `ByRef`, classes, multi-module (B01–B10) | `Investicii/T212` |
| v1.0.4 | `Format()` of a number with a date format (B17) | `Investicii/T212` |
| v1.0.5 | lint **L13**, wider **L1**, named/blank arguments | `Investicii/T212` (R18/R19) |
| v1.0.6 | **R22** — `Empty` as a passed argument (L13 false positive) | `Investicii/T212` |
| v1.0.8 | **R22** completed (expressions), **R23** cross-module L13, **R25** output | `Investicii/T212` |
| v1.0.8 | linter **panic** on BOM / Cyrillic / `İ`; **R28** shadowing | `Investicii/T212` |

## v1.0.3 — found by a real accounting project

Reported against `1.0.1` with runnable repros by a user building an Excel
tax tool (`Investicii/T212`, ~1500 lines of VBA + 97 tests). Numbers in
the left column are the report IDs; the test names are in
`tests/doc_bugs.rs` (`bug74_*` … `bug82_*`).

| ID | Bug | Before | After | Test |
|---|---|---|---|---|
| **B04** | `ByRef` Variant parameter | `qty=0`, **no error** | `qty=10` | `bug74_byref_variant_reaches_the_caller` |
| **B04** | `ByRef` array element | unchanged | `a(2)=11` | `bug74_byref_array_element_writes_back` |
| **B04** | `ByRef` class field | unchanged | `total=1` via `Property Let` | `bug74_byref_class_field_writes_back` |
| **B01** | `ReDim` on a `ByRef` parameter | `IsArray=False` (array vanished) | `True`, `ub=5` | `bug75_redim_in_sub_reaches_the_caller` |
| **B01** | `ReDim` 2D inside a `Sub` | `Err 13` on `UBound` | `UBound1=3`, `b(0,1)=1.17` | `bug75_redim_2d_in_sub_reaches_the_caller` |
| **B01** | bare call `Fill rates` | `unknown procedure: rates` | `rates(0,1)=1.17` | `bug75_bare_call_with_variant_argument` |
| **B02** | `Set x = New MyClass` | `unsupported type` | `qty=10`, `TypeName=CostBook` | `bug76_set_new_user_class` |
| **B03** | `Dim x As New MyClass` | `member_call on a non-object` | `qty=5` (lazy) | `bug77_dim_as_new_is_lazy_and_usable` |
| **B03** | class method calls a module function | `member_call on a non-object` | `cost=200` | `bug77_class_method_calls_module_function` |
| **B05** | `Input$(n, #f)` | `unknown procedure: Input$` | `len=7`, `head=a,b` | `bug78_input_dollar_reads_the_whole_file` |
| **B06** | duplicate procedure names | last one wins, `exit 0` | `Ambiguous name detected` | `bug79_duplicate_procedure_is_an_error` |
| **B07** | `Debug.Print` before an error | lines lost by the CLI | `line 1`, `line 2` kept | `bug80_debug_print_survives_a_later_error` |
| **B10** | several `.bas`/`.cls` files | one file only, manual concat | `load_project` / `--project` | `bug81_project_of_several_modules` |
| **B09** | CLI procedure arguments | `too many arguments` | `a=hello b=world` | (CLI only) |
| **B08** | lint blind to the above | `OK: no issues found` | `ERROR L12` for duplicates | `bug79_*`, `05-lint.md` |

### What was actually wrong (measured, not guessed)

**B04/B01 — the root.** `Env` stored `VbaValue` by value, so a `Sub`
received a copy of its argument and every write vanished. `ReDim`
allocated a **new** `Rc` and stored it in the local copy. Fix: `Env`
scopes now hold `Slot = Rc<RefCell<VbaValue>>`; `assign` writes into the
**slot**, and a `ByRef` parameter receives the caller's slot
(`env.define_slot`). `ByVal` and expressions still get a copy.

Two traps found by the tests, both in this feature:

1. `a(2)` arrives as `Expr::Call { name: "a" }`, **not** `Expr::Index`
   (measured with an AST dump) — both had to be handled.
2. Reading the parameter's value **after** `pop_scope()` returned
   `Empty` → `0`, so `commit` wrote `0` over the caller's `10`. The read
   must happen before the scope is popped.

**B03 — `Dim x As New`.** The parser checked `As` → `Ident` first, so
`New` (a keyword) swallowed the type name and `type_name` stayed `None`.
Fix: check `Keyword::New` first, store it as `Decl::as_new`, and create
the instance lazily on first read (`Interp::autonew`).

**B10 — one project.** `split_modules` separates a concatenated project
at `VERSION 1.0 CLASS` (class module) and `Attribute VB_Name` (standard
module); the class's own `VB_Name` belongs to the class segment. A file
without either stays one module, so existing single-file tests are
unaffected.

**B01 — bare call.** `Fill rates` parsed as `CallStmt { Fill, [Var(rates)] }`
and the interpreter resolved `rates` as a procedure name. Fixed by
dispatching user procedures through `call_with_ast`, which reads the
argument expressions (and so can pass them by reference).

## v1.0.3 — the open bugs after 1.0.3 (same project)

Reported against `1.0.3` by the same accounting project, with runnable
repros (`Investicii/T212/docs/emulator-bugs/OPEN-BUGS.md`).

| ID | Bug | Before | After | Test |
|---|---|---|---|---|
| **B13** | `Property Get X` + `Property Let X` (one name, two accessors) | `Ambiguous name detected` + lint L12 — **no read/write property could compile** | one property, `Total=1` | `bug83_property_get_and_let_share_one_name` |
| **B16** | module-level variable written through a call that goes **via another module** | write silently dropped (`pass=1`, or `0`) | `pass=2` | `bug84_module_state_survives_a_call_through_another_module` |
| **B16** (root) | bare `Sub` name on its own line, defined in **another module** | read as a variable → **call silently skipped** | it is a call | `bug84_bare_sub_name_from_another_module_is_a_call` |
| **B14** | `--project <dir> <Procedure>` | `--project cannot be combined with file arguments` | runs the procedure | `bug85_project_mode_accepts_a_procedure_name` |

### What was actually wrong

**B16 — the dangerous one.** `TRACE` showed the module-level `mCount` was
correctly defined in `scopes[0]`, yet `Inc` never ran: there was **no**
assignment at all. Cause: `known_subs` in the parser is built from the
tokens of **one file**, so a bare `Inc` on its own line in *another* module
became `ExprStmt { Var("Inc") }` — a read of a non-existent variable, which
is `Empty` and does nothing, silently.

Fix: `Stmt::ExprStmt` now asks the interpreter's `procedures` table. A bare
name that is a `Sub` is a call — exactly Excel's rule. The parser stays
module-local (it must not know about other modules); the decision moved to
where the whole project **is** known.

**A wrong hypothesis, recorded.** The report said 1.0.3 gives `pass=1`.
Measured: it gives `pass=0` (in one file too). The difference matters —
`Reset` and `Bump` both resolved to nothing, so the count never moved.
Believing the report's number would have sent me looking for a lost write
instead of a skipped call.

**B13.** `ProcedureTable::add` treated *any* repeated name as a duplicate.
`Property Get X` + `Property Let X` is one property with two accessors —
the standard read/write pattern — so every such class failed to lint **and**
to run. Fix: compare the **kind** as well as the name, both in the
interpreter and in lint L12 (same file and across files). Module-level
`Property Get` also needed a read path (`Total` → `Total::get`), which
`Expr::Var`/`Expr::Call` now have.

**B14.** Two separate defects: `--project` rejected every positional
argument (so only `Main` could run), and it only scanned `.bas`/`.cls`, so
a `--project` over a folder of `.vba` files found nothing.

## v1.0.4 — Format() on a number with a date format

Reported as a "trap": `Format$(serialDate, "yyyy-mm-dd")` returned the
serial number. Measured against real Excel 16.0 with
`scripts/excel-probe.sh`:

| Format | Excel | Emulator 1.0.3 | Now |
|---|---|---|---|
| `Format$(Date, "yyyy-mm-dd")` | `2024-03-15` | `2024-03-15` | ✅ |
| `Format$(CDbl(date), "yyyy-mm-dd")` | `2024-03-15` | **`45366`** | ✅ |
| `Format$(45366, "yyyy-mm-dd")` | `2024-03-15` | **`45366`** | ✅ |
| `Format$(45366, "d")` | `15` | **`45366`** | ✅ |
| `Format$(45366, "mm")` | `03` | **`45366`** | ✅ |
| `Format$(1234.5, "#,##0.00")` | `1,234.50` | `1,234.50` | ✅ |
| `Format$(1234.5, "Standard")` | `1,234.50` | `1,234.50` | ✅ |

**Cause.** `bi_format` chose the formatter by the **type** of the value:
`Date` → date formatter, number → number formatter. Excel chooses by the
**format**. So any date that arrived as a `Double` (from a cell, or via
`CDbl`) printed its serial number.

**Fix.** `date::format_date_serial_checked` returns `None` when the format
has no date/time token; `bi_format` falls back to the number formatter.
The decision is made by fact, not by guessing letters.

⚠️ **The trap inside the fix.** The first version treated *every* letter
`d`/`m`/`y`/`n`/`s`/`h` as a date token, so `Format(1234.5, "Standard")`
became `0ta018ar18` (`d` → day) and `"Currency"` became `Curre0c03`. The
regression was caught by `scripts/_fmtcheck.sh` **before** committing.
`is_named_numeric_format` now excludes the named number formats, and
`bug86_numeric_named_formats_are_not_dates` locks it.

## v1.0.5 — R18 / R19 from the accounting project, plus the bugs behind them

Reported by `Investicii/T212` (`docs/emulator-bugs/OPEN-BUGS.md`) as cases
where the emulator said "green" but Excel refused to compile the workbook.
Measured against **real Excel 16.0** on 2026-12-24.

| ID | Case | Before 1.0.5 | Now |
|---|---|---|---|
| **R18** | `Public Const X = 27` **after** `End Sub` | `--lint` OK, module ran | lint **L1** with the line |
| **R19** | call with a missing required argument | `--lint` OK, argument was `Empty` | lint **L13** with the line |
| — | `Foo(b:=2)` named argument | `2` went to the **first** parameter | fills parameter `b` |
| — | `Foo a, , c` blank position | `c` became the 2nd argument | `c` stays 3rd, blank is `Empty` |
| — | `Foo 1,` trailing comma | parse error (`unexpected token: Newline`) | blank last argument |
| — | `Public Sub Late()` after `End Sub` | swallowed as a module field (vanished) | parsed as a procedure |

### How L13 avoids the false positives that would make it useless

A linter that cries wolf is worse than no linter, so L13 **does not judge**
what it cannot prove. The first implementation (checked in review, not
shipped) would have flagged four ordinary patterns:

| Pattern | Why it must not be flagged |
|---|---|
| `obj.Method x`, `Me.Hide`, `Err.Raise` | a member, not a procedure of this module |
| `arr(i)` while a `Function arr(i)` also exists | indexing, not a call |
| `Function` from **another** module | `--lint` sees one file at a time |
| `Find(What:="*")` — named arg the procedure does not declare | the call is for a COM method |
| `usrMeas(7)` — `Property Get` read | reading a property, not a call |

Three walks were fixed while testing this, each one caught by a test rather
than by reasoning (`r19_walker_sees_statement_and_expression_calls` now
locks all three): statement calls were only visited through their
arguments, `If` conditions were not visited at all, and assignment values
inherited no line.

### Not added on purpose

A rule "a second procedure after `End Sub` is an error" was implemented,
tried on this project's own fixtures, and **removed**: it fired on ordinary
multi-`Sub` modules, and no measurement backs it for procedures (only for
declarations). A false L1 is more expensive than a missed bug.

## v1.0.6 — R22: `Empty` as a passed argument

The only **false positive** found in L13 after it shipped. Reported by
`Investicii/T212` the same day, measured against **real Excel 16.0**.

| Call (`Sub Two(ByVal a As Variant, ByVal b As Long)`) | Excel | 1.0.5 | 1.0.6 |
|---|---|---|---|
| `Two Empty, 0` | ✅ compiles, `a = Empty` | ❌ `L13: required parameter(s) 'a'` | ✅ no report |
| `Two Nothing, 0` | ✅ | ✅ | ✅ |
| `Two , 0` | ❌ *Argument not optional* | ✅ reported | ✅ still reported |

**Root cause — the AST, not the rule.** A blank position and an explicitly
written `Empty` were both `Expr::Empty`, so the linter could not tell a
*missing* argument from a *passed* `Empty`.

**Fix.** `Expr::ExplicitEmpty` for `Empty` written inside an argument list
(same value at runtime; the interpreter maps it to `VbaValue::Empty`).
`parse_call_arg` became `parse_call_arg_here` and is used by **all seven**
argument-list sites, so `Foo Empty, 0` is covered in statements, expressions,
member calls and `With`-relative calls alike.

**Locked on both sides** — `r22_explicit_empty_is_a_passed_argument` (no
report), `r22_real_gaps_are_still_reported` (`Two , 0`, `Two 1`,
`Two 1,`, `Two b:=0` keep their lines), `r22_explicit_empty_reaches_the_parameter`
(the value really arrives), plus two end-to-end tests through the binary.

## v1.0.8 — R22 completed, and R23: L13 across modules

Found by `Investicii/T212` **the same day** `1.0.6` shipped, with runnable
repros in `docs/emulator-bugs/r23-cross-module-l13/`. Measured against
**real Excel 16.0** (2026-12-24).

### ⚠️ The 1.0.6 claim above was wrong — corrected here

The v1.0.6 section says explicit `Empty` is "covered in statements,
expressions, member calls and `With`-relative calls alike". **Measured: only
the statement path was.** The eight *expression*-side argument lists
(`expr_after_name`, member calls, `With`-relative, `obj.Item(k) = v`, …)
still called `parse_expr`, so `x = Two(Empty, 0)` kept reporting L13. The
lesson is the one this project keeps relearning: a claim about coverage is
only true where a test measures it.

| Call | 1.0.5 | 1.0.6 | 1.0.8 |
|---|---|---|---|
| `Two Empty, 0` (statement) | ❌ | ✅ | ✅ |
| `Call Two(Empty, 0)` | ❌ | ✅ | ✅ |
| `x = Two(Empty, 0)` (expression) | ❌ | ❌ **claimed ✅** | ✅ |
| `x = Two(0, Empty)`, `x = Two(Empty, Empty)` | ❌ | ❌ | ✅ |

### R23 — a call to a procedure in **another module** was never checked

```vb
' modA.bas
Public Function Victim(ByVal a As Variant, ByVal b As Long) As Long
' modB.bas
Public Function Caller() As Long : Caller = Victim(1) : End Function
```

| Setup | 1.0.6 | 1.0.8 |
|---|---|---|
| both procedures in ONE file | ✅ L13 | ✅ L13 |
| `Victim` in another module, files listed | ❌ exit 0 | ✅ L13 + "another module" |
| same, via `--lint --project <dir>` | ❌ exit 0 | ✅ L13 |
| cross-module `Victim(Empty, 0)` | exit 0 | exit 0 (correct) |

This is the **mirror of B16**: the decision needs the project-wide procedure
table, exactly as the runtime's `Stmt::ExprStmt` dispatch did. `lint` gained
`lint_in_project(module, src, other_procedures)`; the CLI parses every file
once, collects the procedures and hands each file the **others**. Local
definitions still win.

**R24** (T212) was a symptom of this, not a separate bug — confirmed by their
own measurement and by this fix covering `--project` as well.

### R25 — the file prefix hid issues from `grep`

```
1.0.6:  modB.bas: ERROR L13 (line 4): …     <- `grep '^ERROR'` sees nothing
1.0.8:  ERROR L13 (line 4): …  < modB.bas   <- starts with the level
```

Single-file output is unchanged; codes, line numbers and messages are
unchanged.

### Tests added (637 → 640)

`r22_explicit_empty_in_an_expression_is_not_missing`,
`r23_cross_module_missing_argument_is_reported` (unit **and** end-to-end
through the binary — the latter also locks the R25 format),
`r23_cross_module_explicit_empty_is_not_reported`.

## v1.0.8 — linter panic on non-ASCII, and shadowing (R28)

Both found by `Investicii/T212` (2026-12-25) with runnable repros. Each was
**reproduced here first**, then fixed.

### BUG — `--lint` panicked instead of reporting

```
thread 'main' panicked at src/lint.rs:780:17:
start byte index 1 is not a char boundary; it is inside '\u{feff}'
```

Two text scans (`find_len_numeric_literal` for L11, `has_literal_div_zero`
for L3) mixed **byte** offsets with **slicing a lower-cased string**.
`to_lowercase()` can change length (`İ` → `i` + U+0307), so `lower[i..]`
landed mid-character.

| Input (all legitimate) | 1.0.8 | 1.0.8 |
|---|---|---|
| file with UTF-8 BOM | 💥 panic | `ERROR BOM` + parse error |
| `Dim дата As String` (Cyrillic identifier) | 💥 panic | clean |
| `"İstanbul"` in a string | 💥 panic | clean |
| BOM + both | 💥 panic | `ERROR BOM` |
| 13-case matrix total | **4 panics** | **0** |

Fixed by scanning `char_indices()` and comparing with `eq_ignore_ascii_case`
(so `LEN`, `len`, `Len$` all still match). A BOM is now reported **before**
the parse error, because it is the cause:

```
ERROR BOM (line 1): the file starts with a UTF-8 BOM (EF BB BF). … Save as UTF-8
without BOM (PowerShell 5.1 `Set-Content -Encoding utf8` adds one).
```

### BUG R28 — a local variable lost to a same-named function

```vb
' modDecoy.bas
Public Function Hdr() As String : Hdr = "WHOLE HEADER" : End Function
' modTest.bas
Dim hdr As Variant
hdr = Array("Alpha", "Beta", "Gamma")
Debug.Print hdr(0)      ' 1.0.8: "WHOLE HEADER"  ❌  1.0.8: "Alpha" ✅
```

`Expr::Call` tried **procedures before local variables**, so a function of the
same name in *any* module won over the caller's own array — silently, with a
plausible value. T212 saw a 27-column header collapse to `ColCount=1`.

Fix: a name that **exists in scope** resolves as a value first (array →
element, `Collection`/`Dictionary` → `.Item`); procedure lookup runs after.
`Foo(1)` stays a call when no variable `Foo` exists.

### Not a bug

**L1 false positive in `modUi.bas`** (their report) does **not** reproduce on
1.0.8 or 1.0.8 — `--lint` → exit 0. Their file note agrees ("НЕ СЕ
ПОЯВЯВА"). Nothing changed for it; the two local guards
(`check-decl-order.sh`, `check-args.sh`) still cover the real cases.

### Traps that were NOT bugs

Measured against Excel 16.0 — do not "fix" these:

| Report says | Measured |
|---|---|
| `.vba` as a module gives `unknown procedure: Main` | **works** (fixed in 1.0.2 by multi-module) |
| there is no `Xor` | **wrong** — `5 Xor 3` is `6` in both |
| `CLng(&HFFFFFFFF)` overflows | **wrong** — `-1` in both; Long is signed |
| `Double` loses precision above 2^53 | **correct, and Excel too** |
| `ReDim Preserve` only resizes the last dimension | **correct, and Excel too** |
| `Assert` is reserved | **correct** — it is a reserved word in Excel |

| ID | Bug | Status |
|---|---|---|
| 1 | `Hex()` / `Oct()` missing | **FIXED** — `bi_hex`, `bi_oct` |
| 2 | `Val("&H10")` = 0 | **FIXED** — `&H`/`&O` parsed |
| 3 | `CInt(40000)` succeeded | **FIXED** — Err 6 Overflow |
| 4 | wrong error numbers | **FIXED** — 5/6 instead of 1 |
| 5 | `CSng` returns Double | **partly FIXED** — declared `Single` works; `CSng(x)` still Double |
| 6 | `CBool("False")` = True | **FIXED** — parses True/False/numeric |
| 7 | `&O17` literal did not parse | **FIXED** — lexer radix |
| 8 | `Exp(1000)` = Infinity | **FIXED** — Err 6 Overflow |
| 9 | `Replace` ignored start/count | **FIXED** |
| 10 | `InStr(s, sub, cmp)` broke | **FIXED** — form by argument TYPE |
| 11 | `Split` ignored limit/compare | **FIXED** |
| 12 | `InStrRev` ignored start | **FIXED** |
| 13 | `Left`/`Right` accepted -1 | **FIXED** — Err 5 |
| 14 | `Mid(s, 0)` returned s | **FIXED** — Err 5 |
| 15 | `Len(Null)` = 0 | **FIXED** — Null |
| 16 | `Chr(300)` worked | **FIXED** — Err 5 |
| 17 | `Asc("")` = 0 | **FIXED** — Err 5 |
| 18 | `1E+20` did not parse | **FIXED** — scientific notation |
| 19 | `1e20` printed i64::MAX | **FIXED** — range check |
| 20 | `Format` named numbers ignored | **FIXED** — Standard/Fixed/Currency/... |
| 21 | `Format` named dates mangled | **FIXED** — `Lo0g 15ate` |
| 22 | `String(3, 65)` = "666" | **FIXED** — "AAA" |
| 23 | `Space(-1)` / `String(-1,..)` silent | **FIXED** — Err 5 |
| 24 | `DateSerial` ignored h/m/s args | **FIXED** — 4-6 args accepted |
| 25 | `DateDiff` h/n/s rounded | **FIXED** — truncates (+float epsilon) |
| 26 | `MonthName`/`WeekdayName` → Err 1 | **FIXED** — Err 5 |
| 27 | `WeekdayName` ignored firstdayofweek | **FIXED** — rotates the names |
| 28 | date parse errors → Err 1 | **FIXED** — Err 13 |
| 29 | `TimeValue("25:00")` wrapped silently | **FIXED** — Err 13 |
| 30 | bad `DateAdd`/`DateDiff` interval → 1 | **FIXED** — Err 5 |
| 31 | `IsObject(Nothing)` = False | **FIXED** — True |
| 32 | `UBound`/`LBound` on non-array → Err 1 | **FIXED** — Err 13 |
| 33 | `"a" & Null` = `"aNull"` | **FIXED** — `"a"` |
| 34 | (`&` fix had to be placed **before** null-propagation) | see note |
| 35 | `LBound`/`UBound` missing dimension → Err 1 | **FIXED** — Err 9 |
| 36 | `GetAttr` of a file = 0 | **FIXED** — 32 (`vbArchive`), 33 read-only |
| 37 | `Dir` was a stub (no wildcards, no iteration) | **FIXED** — real `Dir` |
| 38 | `SetAttr` was a silent no-op | **FIXED** — `vbReadOnly` works |
| 39 | `Loc` in sequential mode = raw byte | **FIXED** — `pos \ 128` |
| 40 | `FileLen` of an open file = 0 | **FIXED** — size before opening |
| 41 | `LOF`/`EOF` edge cases | **verified** — no change needed |
| 42 | `FreeFile` numbers | **verified** — no change needed |
| 43 | `FileDateTime` type/errors | **verified** — no change needed |
| 44 | `Seek`/`Input(n,#f)` documented as missing | **documented** |
| 45 | `:` swallowed as a call argument | **FIXED** |
| 46 | `Hello: Hello` silently ran once | **FIXED** — label only if `GoTo` target |
| 47 | `Byte` in `Get #` took 2 bytes | **FIXED** — 1 byte |
| 48 | `For` turned a typed counter into `Double` | **FIXED** — keeps Integer/Long/Byte |
| 49 | `MsgBox` always returned `vbOK` (1) | **FIXED** — per button set |
| 50 | `ShellWait` lost the exit code (`0` + `Err 5`) | **FIXED** — exit code is the value |
| 51 | `Shell` returned `Long` | **FIXED** — `Double`, like Excel |
| 52 | `Environ(n)` (numeric form) did not exist | **FIXED** — whole `NAME=value` row |
| 53 | `InputBox` return type/value | **verified** — `String`, `""` |
| 54 | `Beep` / `DoEvents` no-ops | **verified** — intentional |
| 55 | `xlValue` was spelled `xlavalue` | **FIXED** — silent `Empty` |
| 56 | `Weekday(d, vbUseSystem)` crashed | **FIXED** — 0 = Sunday-first |
| 57 | `^` left-assoc; `Not` above comparisons | **FIXED** — `512`, `-4`, `Not a = b` |
| 58 | `Erase` destroyed a fixed-size array | **FIXED** — resets elements |
| 59 | method→sibling method lost the field write | **FIXED** — outermost frame writes |
| 60 | `d.Item(k) = v` was a silent no-op | **FIXED** — writes the key |
| 61 | `.Add` existing key had no error number | **FIXED** — Err 457 |
| 62 | date serials before 1900-03-01 | **documented** — 2..60 (Excel 1..60) |


Bug 35 came from `docs/ai/builtins/arrays/`. `LBound(a, 2)` on a 1-D
array and `UBound(m, 3)` on a 2-D array both raised `Err 1`; Excel
raises `Err 9` (Subscript out of range). Fixed, with the `Err 13` for a
non-array argument already handled in the previous round.

**Bug 33 note:** the fix had to go *before* the general null check in
`eval_binop`, because that check returns `Null` for **every** operator.
First attempt put the concat branch inside the `match` — unreachable
dead code that compiled fine and changed nothing. Checking the actual
output rather than assuming the edit worked caught it.

Bugs 31-33 came from `docs/ai/builtins/typecheck/`. Every claim was
verified against the binary, and three against Microsoft's documentation:
`IsObject` ("returns True even if the variable has been set to Nothing"),
`Len` (bytes for a typed variable, characters for a Variant), and the
`&` operator's handling of `Null`.

Bugs 9-23 were found while writing `docs/ai/builtins/strings/`; 24-30
while writing `docs/ai/builtins/dates/`. Same method every time: execute
the documented example, compare with Excel, fix the difference, lock it
with a test.

**The float-epsilon detail (bug 25):** `.trunc()` alone broke exact
boundaries — `DateDiff("s", d, DateAdd("n", 5, d))` gave 5399 because
`0.0625 * 86400` is `5399.999999999999`. But `.round()` was wrong in the
other direction (90 minutes became 2 hours). The fix is `.trunc()` plus
a relative 1e-9 epsilon. The existing integration test
`date_diff_intervals` caught the first attempt — which is exactly what
tests are for.

---

## 1. `Hex()` / `Oct()` were missing

| | Before | After | Excel |
|---|---|---|---|
| `Hex(255)` | `Err 35` | `"FF"` | `"FF"` |
| `Oct(8)` | `Err 35` | `"10"` | `"10"` |

Like Excel, a value that fits in 16 bits renders as 16 bits
(`Hex(-1)` = `"FFFF"`); larger values use 32.

**Known limitation:** no separate `Integer`/`Long` variant, so `Hex(-1&)`
also gives `"FFFF"` instead of `"FFFFFFFF"`. Documented in `hex.md`.

## 2. `Val()` did not parse `&H` / `&O`

| | Before | After | Excel |
|---|---|---|---|
| `Val("&H10")` | `0` | `16` | `16` |
| `Val("&O17")` | `0` | `15` | `15` |

## 3. `CInt` / `CLng` had no range check

| | Before | After | Excel |
|---|---|---|---|
| `CInt(40000)` | `40000`, no error | `Err 6` | `Err 6` |
| `CLng(3e9)` | `3000000000`, no error | `Err 6` | `Err 6` |

**The most dangerous bug**: the emulator was *more permissive* than
Excel, so a macro that passed here could fail on paste.

## 4. Wrong error numbers

| Call | Before | After | Excel |
|---|---|---|---|
| `Sqr(-1)` | 1 | **5** | 5 |
| `Log(0)`, `Log(-1)` | 1 | **5** | 5 |
| `CByte(300)`, `CByte(-1)` | 1 | **6** | 6 |

`CInt("")` is still 1 instead of 13: the type-mismatch path is in the
shared `need_num` helper, and changing it would affect many functions.
Tracked separately.

## 5. `Single` — now works for a **declared** variable

| | Before | After | Excel |
|---|---|---|---|
| `Dim s As Single : TypeName(s)` | `"Double"` | **`"Single"`** | `"Single"` |
| `Dim s As Single : VarType(s)` | 5 | **4** | 4 |
| `Dim s As Single : s = 0.1 : Debug.Print s` | `0.10000000149011612` | **`0.1`** | `0.1` |
| `"a=" & s` | `a=0.10000000149011612` | **`a=0.1`** | `a=0.1` |
| `s = 0.1` vs `d = 0.1` (Single vs Double) | equal | **different** | different |
| `TypeName(CSng(1.5))` | `"Double"` | `"Double"` | `"Single"` |
| `Dim q!` (type character) | Variant | Variant | `Single` |

### Why the minimal version

A real `Single(f32)` variant of `VbaValue` would mean ~16 new `match`
arms plus a manual review of 16 `catch-all` arms (`_ => None`) that
would otherwise swallow a `Single` **silently** — exactly the class of
bug this project keeps hunting. The measured benefit did not justify it:

- **0** occurrences of `CSng(` in the 47 real modules.
- **65 of 67** `As Single` are MSForms `Left/Top/Width` coordinates — and
  MSForms is not emulated at all.

So instead of a new variant, three targeted changes:

1. **Rounding on assignment.** `Interp::as_declared_type` sends the value
   through `f32` when the target name is declared `As Single`
   (`VbaValue::as_single_precision`). This is the storage-size effect —
   the only thing that changes a *value*.
2. **Declared type wins for `TypeName`/`VarType`.** Builtins only see the
   value, so `single_type_query` runs at the `Expr::Call` site, where the
   argument AST still has the name.
3. **7-significant-digit display.** `VbaValue::as_single_string` is used
   for a bare `Debug.Print s` and for `&` with a `Single` operand
   (`Interp::print_value` / `concat_operand`).

### What still differs

- `TypeName(CSng(x))` is `"Double"` — `CSng` returns an *expression*, and
  an expression has no declaration to consult. Documented in `csng.md`.
- An **expression** built from a `Single` is a `Double` again
  (`TypeName(s * 2)`), which matches Excel: `Single * Integer` promotes.
- `Dim q!` — the `!` type character — is **not** supported: the lexer has
  no `!` token, so the suffix is dropped. Write `Dim q As Single`.

**Guarded by** `tests/doc_bugs.rs` `bug63_*` (6 tests).

## 6. `CBool()` of a string was always `True`

| Call | Before | After | Excel |
|---|---|---|---|
| `CBool("False")` | `True` | `False` | `False` |
| `CBool("0")` | `True` | `False` | `False` |
| `CBool("abc")` | `True` | `Err 13` | `Err 13` |
| `CBool(Null)` | `False` | `Null` | `Null` |

## 7. Octal literals `&O17` did not parse

| | Before | After | Excel |
|---|---|---|---|
| `&O17` | parse error | `15` | `15` |
| `&O10` | parse error | `8` | `8` |

## 8. `Exp()` overflowed silently

| | Before | After | Excel |
|---|---|---|---|
| `Exp(1000)` | `Infinity`, Err 0 | `Err 6` | `Err 6` |

---

## 9. Files group (`docs/ai/builtins/files/`)

### 36. `GetAttr` returned `0` for every file

| Call | Before | After | Excel |
|---|---|---|---|
| `GetAttr("a.txt")` | `0` | **`32`** | `32` |
| `GetAttr("folder")` | `16` | `16` | `16` |
| `GetAttr` of a read-only file | `0` | **`33`** | `33` |
| `GetAttr("nope.txt")` | `0`, **no error** | **`Err 53`** | `Err 53` |

Microsoft's page defines `vbArchive = 32` as "File has changed since
last backup" and its worked example says `GetAttr("MYDIR") = 16`. Windows
marks every new/changed file with Archive, so a plain file is **32**.
A macro written as `If GetAttr(f) And vbArchive Then` was silently
always false. The silent `0` for a missing file was worse: `On Error`
code could not tell "exists" from "missing".

### 37. `Dir` was a stub

Before: `Dir(path)` returned the file name **only if the exact path
existed**. So `Dir("*.txt")` was `""` and every
`Do While Dir <> ""` loop was dead code.

After: a real search.

```vba
Dir("*.txt")            ' first match, starts a NEW search
Dir                     ' next match from the same search
Dir("sub\*.txt")        ' a different folder
```

- `*` and `?` wildcards, **case-insensitive** (`"*.TXT"` finds `a.txt`)
- names are **sorted** case-insensitively, as Excel does on Windows
- `""` at the end — **not an error**
- only **files**: `attributes` is not implemented (documented)

The first implementation **panicked** with
`removal index (is 0) should be < len` because `remove(0)` ran before the
emptiness check. A `bug37_dir_on_an_empty_directory_is_empty_string`
test now locks that. The `*` matcher has real backtracking:
`Dir("bt_a*1.txt")` must find `bt_a1.txt`, `bt_aa1.txt` and
`bt_aaa1.txt`.

### 38. `SetAttr` was a silent no-op

`SetAttr "f", vbReadOnly` returned `Empty` and changed nothing, so
`GetAttr("f")` stayed `32` where Excel gives `33`. Now `vbReadOnly` is
really applied and cleared; `vbHidden`/`vbSystem` need Windows API calls
that `std::fs` does not expose, and are documented as ignored.

### 39. `Loc` in sequential mode was the raw byte offset

Microsoft's `Loc` page: *"Sequential — current byte position in the file
divided by 128."* The emulator returned the byte offset:

| | Before | After | Excel |
|---|---|---|---|
| `Line Input` of a 7-byte line, then `Loc(1)` | `8` | **`0`** | `0` |

Binary mode stays 1-based and is now in the same coordinate system as
`Seek #n, pos`: `Seek #1, 3` → `Loc(1)` is `3`, and reading one byte
moves it to `4`. (The documentation says "position of the last byte read
or written", which is ambiguous; the `Seek` statement's "position for the
**next** read/write, 1 – 2,147,483,647" settles it.)

### 40. `FileLen` of an **open** file returned `0`

Microsoft: *"If the specified file is open when the FileLen function is
called, the value returned represents the size of the file immediately
before it was opened."*

| | Before | After | Excel |
|---|---|---|---|
| open for `Output`, `Print #1, "AB"`, `FileLen(p)` (old size 7) | `0` | **`7`** | `7` |
| `LOF(1)` in the same state | `4` | `4` | `4` |

This was the "FileLen mystery" in `HANDOVER.md` §3 — it was never an
emulator bug, just the documented behaviour measured by mistake. Now
`FileHandle` stores `orig_len` from **before** the truncation.

### 41-43. Verified, no change needed

`LOF` (size, does not move with reads), `EOF` (empty file → `True`,
`Output` → `True`, unopened number → `Err 52`), `FreeFile` (skips open
numbers, reuses closed ones) and `FileDateTime` (a real `Date`, missing
file → `Err 53`) already matched Excel and Microsoft's docs.

### 44. `Seek` and `Input(n, #f)` do not exist — documented

- **`Seek(n)` as a function**: `Seek` is a statement and a lexer keyword.
  `x = Seek(1)` is a **parse error** — in Excel too. `Seek #n, pos`
  works; read the position back with `Loc(n)`.
- **`Input(n, #f)`**: Microsoft's `Loc` example reads one character at a
  time with `Input(1, #1)`. The emulator has no such function; use
  `Get #n, , b` with `Dim b As Byte`.

So the files group is **8 functions**, not 9.

### 45-46. `:` did not separate statements in three places

Found while writing `files/`. **Measured against the committed binary
(`80ed553`) and against the fixed one:**

| Code | Committed | Fixed |
|---|---|---|
| `Dim a As Long: a = 10` | ✅ `10` | ✅ `10` |
| `a = 1: b = 2` | ✅ `3` | ✅ `3` |
| `Err.Clear: Debug.Print "ok"` | ❌ `parse error: Op(Colon)` | ✅ `ok` |
| `Debug.Print "a": Debug.Print "b"` | ❌ `parse error: Op(Colon)` | ✅ `a`, `b` |
| `Hello: Hello` (two sub calls) | ⚠️ prints `hi` **once** (silently) | ✅ `hi`, `hi` |

So the **assignment** form already worked (`parse_stmt` turns the `:` into
a `Nop` and the next name parses as a new assignment). The real bugs were:

1. **`:` was swallowed as a call argument.** `Err.Clear: …`,
   `Debug.Print "x": …` and `obj.Method …: …` sent the `:` into
   `parse_call_arg` / `parse_expr`. Three separate end-of-argument checks
   now include `Token::Op(Op::Colon)`.
2. **`Hello: Hello` silently lost the second call.** `Ident ':'` was
   *always* a label, so the second `Hello` was swallowed as one more
   argument of the first. The label rule is now: **a label only if the
   name is the target of a `GoTo` in the same module**
   (`Parser::labels`, filled by `collect_goto_targets`). VBA requires
   every `GoTo` target to exist, so real labels are always referenced.
   `Skip:` and `On Error GoTo Handler` still work — locked by
   `bug45_labels_and_on_error_goto_still_work`.

A dead branch in `postfix_from` made bug 1 possible: `Expr::Var(..)` with
a leading `.` was listed as "callable", so a bare name followed by `(`
swallowed the parenthesis. That branch could never run for `.Item("k")`
(handled earlier in `parse_primary`) — removed.

### 47. `Byte` in `Get #` / `Put #` took 2 bytes

`BinType::from_vba_type("byte")` returned `Integer` (2 bytes), so
`Get #1, , b` with `Dim b As Byte` skipped 2 bytes and moved `Loc` by 2.
In VBA `Len(b)` is **1**. Added a `BinType::Byte` variant (1 byte,
unsigned). Caught by the `Loc` tests, not by theory.

---

## 10. Misc group (`docs/ai/builtins/misc/`)

### 48. `For` turned a typed counter into a `Double`

| Code | Before | After |
|---|---|---|
| `Dim i As Long : i = 7` → `TypeName(i)` | `Long` | `Long` |
| `For i = 1 To 2 : Next i` → `TypeName(i)` | **`Double`** | **`Long`** |
| `Dim j As Integer` → after a `For` | **`Double`** | **`Long`** |
| `Dim d As Double` → after a `For` | `Double` | `Double` |

`Stmt::For` assigned `VbaValue::Float(i)` unconditionally. The damage was
not cosmetic: any function that inspects the argument **type** took the
wrong branch.

It surfaced as `Environ(i)` returning `""` **inside a loop** and working
**outside** it — one of the most confusing symptoms of the session. The
counter now keeps its declared `Integer`/`Long`/`Byte` type; anything
else stays `Double`.

### 49. `MsgBox` always returned `vbOK` (1)

Microsoft defines `VbMsgBoxResult`: `vbOK`=1 … `vbYes`=6 … `vbNo`=7, and
the **buttons group** (0–5) decides which one comes back.

| Call | Before | After |
|---|---|---|
| `MsgBox("a", vbYesNo)` | `1` | **`6`** (`vbYes`) |
| `MsgBox("a", vbRetryCancel)` | `1` | **`4`** (`vbRetry`) |
| `MsgBox("a", vbAbortRetryIgnore)` | `1` | **`3`** (`vbAbort`) |
| `MsgBox("a", vbYesNo Or vbCritical Or vbDefaultButton2)` | `1` | **`6`** |

**The dangerous part:** `If MsgBox("…", vbYesNo) = vbYes Then` was
silently **always False**, so the whole "yes" branch of a macro never
ran. Nobody sees an error — the code just does the wrong thing.

The dialog reports its **first** button, because nobody can click;
icons (16/32/48/64) and default-button flags (256/512/768) are masked out
with `buttons And 7`, exactly as Microsoft groups them.

### 50. `ShellWait` lost the exit code

| Call (`--allow-shell`) | Before | After |
|---|---|---|
| `ShellWait("cmd /c exit 0")` | `0`, `Err 0` | `0`, `Err 0` |
| `ShellWait("cmd /c exit 3")` | **`0`, `Err 5`** | **`3`, `Err 0`** |
| `ShellWait("no_such_prog")` | `0`, `Err 5` | **`1`**, `Err 0` |

The exit code **is** the result. `findstr`, `diff`, `robocopy` and
`exit 1` return non-zero for perfectly normal outcomes ("not found",
"files differ"). Treating that as an `Err` meant every caller had to wrap
the call in `On Error Resume Next` — and then the value was `0` anyway.
`Err 53` is now reserved for "the command line could not be started".

### 51. `Shell` returned `Long`

Microsoft: *"returns a Variant (Double) representing the program's task
ID"*. `TypeName` now gives `Double` and `VarType` gives 5, as in Excel.
The value is still `0` when shell is disabled (a deliberate silent zero
so `If Shell(x) = 0 Then` does not abort a run).

### 52. `Environ(n)` — the numeric form did not exist

Microsoft has two forms: `Environ("NAME")` returns the value, and
`Environ(n)` returns the **whole `"NAME=value"` row** at a 1-based
position. Only the first existed, so Microsoft's own walk-the-table
example never ran:

```vba
Do
    EnvString = Environ(Indx)
    If Left(EnvString, 5) = "PATH=" Then Exit Do   ' never true
    Indx = Indx + 1
Loop Until EnvString = ""                           ' stopped immediately
```

Now implemented. Two details worth knowing:

- **Rows are sorted by name** so `Environ(1)` is the same variable on
  every call (the OS order is arbitrary).
- **cmd.exe's fake `=C:` / `=::` entries are skipped.** They have an
  empty name, Excel does not show them, and they made `Environ(1)` return
  `"=::=::\"` — which broke the loop above on its first iteration.
- The numeric argument is **rounded** (Microsoft), so a `Double` counter
  works.

### 53-54. Verified, no change needed

- **`InputBox` is `String`, not `Null`**, and returns `""` (Cancel) —
  matching Microsoft: *"If the user chooses Cancel, the function returns
  a zero-length string"*. The `default` argument cannot prefill anything
  because there is no text box.
- **`Beep` / `DoEvents` are no-ops** by design: a test runner must not
  beep, and there is no message pump. Both exist so real code parses, and
  both return `Empty`.

---

## 11. Constants group (`docs/ai/constants/`)

The method was: **print every one of the 127 constants** and compare.
That is how both bugs below were found — neither could be noticed by
reading code or by any existing test.

### 55. `xlValue` was spelled `xlavalue`

| | Before | After |
|---|---|---|
| `Debug.Print xlValue` | *(empty line)* | `1` |
| `IsEmpty(xlValue)` | **`True`** | `False` |
| `xlCategory` (neighbour) | `2` | `2` |

The `CONSTANTS` table had one extra `a`. A typo in a constant name is
**completely silent**:

```vba
On Error Resume Next
Debug.Print IsEmpty(xlLegend)   ' True
Debug.Print Err.Number          ' 0   ← no error
```

`--lint` catches it **only** with `Option Explicit`:

| File | `--lint` |
|---|---|
| `Option Explicit` + `x = xlLegend` | `ERROR L2: undeclared variable xlLegend` |
| no `Option Explicit` | `OK: no issues found` |

**Guard:** `bug55_every_shipped_constant_resolves` builds one program
that prints `IsEmpty(x)` for all 127 names. A typo anywhere fails the
test, whichever group it is in.

### 56. `Weekday(d, vbUseSystem)` crashed the run

`vbUseSystem` and `vbUseSystemDayOfWeek` are both **0** — the documented
"take the base from the locale" value. `bi_weekday` rejected `0`:

```
Runtime error: Weekday: firstdayofweek must be 1..7 (got 0)
```

So the emulator exported a constant that **broke the function it was
exported for**, and the failure aborted the whole program rather than
raising a catchable error.

| Call | Before | After |
|---|---|---|
| `Weekday(#3/15/2024#, vbUseSystem)` | **crash** | **`6`** |
| `Weekday(#3/15/2024#, vbUseSystemDayOfWeek)` | crash | `6` |
| `Weekday(#3/15/2024#, 0)` | crash | `6` |
| `WeekdayName(1, False, vbUseSystem)` | crash | `"Sunday"` |
| `Weekday(d, 9)` | error | error (unchanged) |

The emulator has no locale, so `0` maps to Sunday-first (1) — documented
in `constants/vb-date.md`.

### Also verified while writing the group

- **All 127 constant values** match the table (locked by
  `bug55_constant_values_are_the_documented_ones`).
- **`xlSheetVisible` = -1, `xlSheetHidden` = 0, `xlSheetVeryHidden` = 2**
  ✅ matches Microsoft.
- **`xlOpenXMLWorkbook` = 51, `xlOpenXMLWorkbookMacroEnabled` = 52,
  `xlWorkbookNormal` = -4143** ✅ matches Microsoft.
- **`vbObjectError` = -2147221504** ✅ (`0x80040000` as a signed `i32`).
- **37 constants the docs list as absent are absent** — locked by
  `bug55_documented_missing_constants_are_still_missing`, so if one is
  added the docs must be updated.
- **`RGB()` is not implemented** (`Err 35`) — documented in
  `constants/vb-color.md`.
- **`TypeName(1)` is `Long` here**, not `Integer` (documented limitation,
  same root cause as `Hex(-1&)`), locked by
  `bug55_integer_literals_are_long`.

---

## 12. Syntax group (`docs/ai/syntax/`)

Method: **evaluate expressions and run every statement form**, then
compare with Microsoft and with the expected result. Two operators and
one statement were wrong.

### 57. Operator precedence: `^` associativity and `Not`'s level

Microsoft's *Operator precedence* table puts **Exponentiation above
Negation** and lists `Not` in the **logical** group (`And`/`Or`/`Xor`),
below the comparisons.

| Expression | Before | After | VBA |
|---|---|---|---|
| `2 ^ 3 ^ 2` | **`64`** | **`512`** | 512 (right-assoc) |
| `-2 ^ 2` | **`4`** | **`-4`** | -4 (`^` over unary `-`) |
| `Not 1 = 2` | **`False`** | **`True`** | True (`Not (1 = 2)`) |

**Root causes:**

1. `peek_binop` listed `^` at level 10 and `parse_binary` consumed it
   left-associatively. `^` is now handled by a dedicated **right-recursive
   `parse_power`** and removed from `peek_binop` entirely.
2. `parse_unary` treated `-` and `Not` identically at the primary level.
   Unary `-` now calls `parse_power` (so `^` is absorbed first), and
   `Not` moved to `parse_binary` at `NOT_BP = 3` — between comparisons
   (4) and `And` (2).
3. `parse_unary`'s fallthrough called `parse_postfix` instead of
   `parse_power`, so a bare `2` never reached the `^` handler. That made
   `2 ^ 3` a parse error mid-fix.

⚠️ **`Not` must not return early.** The first version of the fix
`return`ed from `parse_binary` after parsing `Not …`, so
`Not True And False` failed — the outer `And` was never consumed. It now
only replaces `lhs` and lets the loop continue.

### 58. `Erase` destroyed a fixed-size array

Microsoft (`Erase` statement): *"Erase recovers no memory for fixed-size
arrays."* The elements are reset, the array stays.

| | Before | After |
|---|---|---|
| `Dim n(1 To 3) As Long` then `Erase n` | `IsArray` **False**, `LBound` → `Err 13` | **`True`**, bounds `1..3` |
| elements | gone | **`0`** (numeric), **`""`** (String), **`Empty`** (Variant) |
| `Dim d()` + `ReDim` then `Erase d` | `Empty` | array, empty (`UBound` = `-1`) |

`Erase` was compiled to `Assign { value: Empty }`, so the interpreter had
no way to know whether the array was fixed. It now emits
`Stmt::Erase { target }`, and `Interp` decides from a `fixed_arrays`
set filled at `Dim` time.

⚠️ **Documented approximation:** `fixed_arrays` is keyed by name, not by
scope, so two procedures declaring the same array name share one entry.
Invisible for normal code (arrays are local); noted in the source.

### Also verified while writing the group

- **All 21 binary operators and 3 unary forms** — precedence,
  associativity and sign rules locked by tests.
- **`+` does NOT concatenate**: `"a" + "b"` → **`Err 1`**; `"1" + "2"` →
  `3`. Only `&` joins text.
- **`/` never truncates** (`10 / 4` = `2.5`); `\` truncates toward zero
  (`-7 \ 2` = `-3`); `Mod` follows the dividend.
- **`Not` on integers is bitwise**: `Not 10` = `-11`.
- **All 34 statement forms** run — `Enum`/`Type`/`Const`, fixed and
  dynamic arrays, `ReDim Preserve`, one-line `If`, `Select Case` with
  `To`/lists, all five loop forms, `Sub`/`Function`/bare call.
- **`Version` and `Step` are the only contextual keywords**; everything
  else in the keyword table is reserved (`Dim then` is a parse error with
  a clear message).
- **`Eqv` / `Imp` are NOT operators** — they lex as identifiers, so
  `(True Eqv True)` is a parse error, and the bare
  `Debug.Print True Eqv True` prints **`TrueTrue`** (three expressions
  concatenated). Documented as a trap.
- **Line continuation `_`** works.

---

## 13. Examples group (`docs/ai/examples/`)

Method: write the example the page shows, **run it**, and put the real
output on the page. Four problems surfaced, three of them silent.

### 59. A method calling a sibling method lost the field write

```vba
Public Function TryWithdraw(amount As Double) As Boolean
    If amount > mBalance Then
        TryWithdraw = False
    Else
        Withdraw amount          ' ← this write vanished
        TryWithdraw = True
    End If
End Function
```

| Call | Before | After |
|---|---|---|
| `TryWithdraw(20)` on a balance of 120 | `True`, balance **120** | `True`, balance **100** |
| `TryBump(10)` with `mN = 5` | `True`, `mN` **5** | `True`, `mN` **15** |

**Cause:** every class frame copied the fields into its scope and wrote
**all of them** back on exit. The inner `Withdraw` wrote `mBalance` to the
object; then the outer `TryWithdraw` exited and wrote its own **stale**
copy over it. The last frame to exit won.

**Fix:** track which objects have an active frame (`Interp::class_frames`).
Only the **outermost** frame writes fields back to the object; an inner
frame transfers its values to the enclosing scope *after* `pop_scope`
(reading them before the pop would just write the same stale copy back —
the first version of the fix did exactly that and changed nothing).

⚠️ This is not full reference semantics — `Me` fields are still a copy in
the scope — but it removes the lost write that real code hits.

### 60. `d.Item(key) = value` was a silent no-op

| | Before | After |
|---|---|---|
| `d.Add "Key", 1` then `d.Item("Key") = 9` | `d("Key")` **1** | **9** |
| `Set d.Item("Key") = 7` | `1` | **7** |
| `d.Item("new") = 5` (missing key) | not added | **added**, `Count` +1 |

**Cause:** the parser's `member_parts` **dropped the arguments**, so
`d.Item("Key") = 9` became `MemberAssign { object: Var("d"), member:
"Item" }`. The interpreter then stored a property literally named `Item`.
No error — `d("Key")` simply kept its old value.

**Fix:** `member_parts_args` keeps the args, and a new `member_assign_from`
wraps them in `Expr::MemberCall` so the interpreter sees the key. A
dedicated branch in `Stmt::MemberAssign` writes to `dict_entries`.

Two paths had to be fixed: `parse_set_like` (the `Set` form) and
`parse_ident_stmt`'s `obj.Prop = v` branch (the plain `=` form), plus the
`Range("A1").Value = x` chain.

### 61. `.Add` on an existing key had no error number

Excel: **Err 457** — *"This key is already associated with an element of
this collection"*. The emulator raised a bare message, so `Err.Number` was
`0` and `On Error` could not distinguish it. Now `Err#457`.

### 62. Date serials before 1900-03-01 — **documented, not "fixed"**

Measured:

| Date | Emulator | Excel |
|---|---|---|
| `1899-12-30` | **0** | 0 |
| `1900-01-01` | **2** | **1** |
| `1900-02-28` | **60** | 60 |
| `1900-03-01` | **61** | 61 |

Microsoft's `Date data type` page states the epoch explicitly: *"Negative
whole numbers represent dates before 30 December 1899."* Counting from
1899-12-30 makes `1900-01-01` = **2**. Excel starts at 1 and injects a
phantom `1900-02-29`, which is why they realign at 1900-03-01.

**The emulator is internally consistent** (round-trip works), so this is
kept and documented. It corrected an existing error in
`builtins/dates/_all.md`, which claimed `1..59`; the truth is `2..60`.

### Also verified while writing the group

- **`Class_Initialize`** runs on `New`; `TypeName(obj)` is the class name.
- **A class cannot be loaded from the CLI**: the binary takes one file,
  and a file starting with `VERSION 1.0 CLASS` is a class module end to
  end, so its `Sub Main` is never registered. Concatenating the two files
  gives `unknown procedure: Main`. Classes are loaded with **two
  `Interp::load()` calls** — documented in `examples/class-module.md`.
- **`ByRef` mutates elements but not the whole variable** — the
  `SortByColumn` example returns a new array for this reason.
- **`Format(1.005, "0.00")` is `1.00`**, not `1.01` — binary float, same
  as Excel.
- **`"Bob" < "alice"` is `True`** (`Option Compare Binary`).
- **All seven example outputs** are locked by
  `example_*_matches_the_page` tests, so a page cannot drift from the
  binary.

---

## Not a bug (recorded so nobody "fixes" it)

`Debug.Print True` prints `True`, not `-1`. This **matches Excel**. The
first draft of `ai-workflow.md` claimed otherwise; the binary was right
and the doc was corrected.

---

## Documentation corrections (not emulator bugs)

Three claims in the first draft of `docs/ai/` were **wrong about Excel**,
not wrong about the emulator. They were found by checking Microsoft's
documentation and by the user pushing back. Recorded so nobody repeats
them.

| Claim I made | Reality |
|---|---|
| `Len(CLng(1))` = **4** in Excel | **1**. `CLng(1)` is an *expression*, so Excel treats it as a Variant and returns the character count. The byte size (4) applies only to a **typed variable**: `Dim i As Long : Len(i)` = 4. |
| `Debug.Print True` prints `-1` | Prints `True` (the word). The numeric value *is* -1, and Excel prints the word too. |
| `TypeName(Range("A1"))` = `"Range"` | `"Object"` — the stub has no type name. |

The emulator is **correct** for `Len(expression)`. The remaining real
difference is `Len(typedVariable)`, documented in `strings/len.md`.

---

## Verification

```
cargo test --test doc_bugs   →  140 passed
cargo test                   →  542 passed, 0 failed
cargo clippy --all-targets   →  0 errors
cargo fmt --check            →  clean
```

(206 lib + 140 doc_bugs + 91 integration + 89 parser_features + 6
readme_examples + 10 tutorial)

Every fix was reproduced first, then fixed, then locked down with a test.
The files-group examples were additionally run through the release
binary in a **clean sandbox**, because the default sandbox is shared
between runs and stale files from earlier probes show up in `Dir`.

### The method, unchanged

1. Run the code with `target/release/vba-emulator.exe`
2. Compare with what Excel / Microsoft's documentation says
3. If they differ, fix the **code** or the **documentation**
4. Add a test named `bugNN_…` in `tests/doc_bugs.rs`
5. Record it here

Three of the files-group "bugs" were **my own wrong assumptions**, not
emulator bugs — recorded so nobody repeats them:

| I assumed | Reality |
|---|---|
| `Seek #n, 3` → `Loc` = 2 | `Loc` = **3**. `Seek` sets the position of the **next** operation, 1-based; `Loc` reports the same number. |
| `Byte` in `Get #` is 2 bytes | **1 byte**. `Len(b)` = 1 for `Dim b As Byte`. |
| `Dir` on a shared sandbox lists 2 files | It lists whatever earlier runs left there. Use `--sandbox <fresh dir>` when verifying examples. |
| `a = 1: b = 2` never parsed | It **did** parse. Only `:` after a **call** (`Err.Clear:`, `Debug.Print "x":`) broke. Proven by building `80ed553` in a detached `git worktree` and running the same fixtures through both binaries. |

That last one is the lesson of the session: **build the baseline and run
it**, instead of inferring the old behaviour from reading the code. The
first `_FIXED.md` draft claimed `a = 1: b = 2` was broken; the committed
binary disproved it.

## Session: `misc` → `constants` → `syntax` → `examples` → doc links

### Bugs 48–73 (summary; details in the sections above)

| # | Bug | Status |
|---|---|---|
| 48 | `For i = …` retyped a `Dim i As Long` to `Double` | **FIXED** |
| 49 | `MsgBox` always returned `1` | **FIXED** — honours `vbYesNo` group |
| 50 | `ShellWait` returned `0` + `Err 5` for a non-zero exit | **FIXED** — exit code is the value |
| 51 | `Shell` returned `Long` | **FIXED** — `Double`, as Microsoft says |
| 52 | `Environ(n)` did not exist | **FIXED** |
| 53 | `Beep`/`DoEvents` — verified no-ops | documented |
| 54 | `InputBox` returns `""` as `String` | documented, matches MS |
| 55 | `xlValue` spelled `"xlavalue"` | **FIXED** |
| 56 | `Weekday(d, vbUseSystem)` crashed | **FIXED** |
| 57 | `2^3^2`, `-2^2`, `Not 1 = 2` wrong | **FIXED** |
| 58 | `Erase` destroyed a fixed-size array | **FIXED** |
| 59 | a method calling a sibling method lost the write | **FIXED** |
| 60 | `d.Item(k) = v` silently did nothing | **FIXED** |
| 61 | `Dictionary.Add` on an existing key had no error | **FIXED** — Err 457 |
| 62 | serials before 1900-03-01 off by one | documented (not fixed) |
| 63 | `Dim s As Single` reported `Double` | **partly FIXED** — minimal form |

### New: bugs 64–73 are **documented differences**, not fixes

Writing `06-objects.md` turned up ten behaviours that differ from Excel.
None is a crash, so they are **documented rather than changed** — the
correct behaviour is debatable and the emulator's is at least
self-consistent:

| # | Documented behaviour | Excel |
|---|---|---|
| 64 | `.Item(missing)` **read** returns `Empty`, does not add the key | adds the key |
| 65 | `.Item(missing) = v` **write** does add the key | same ✅ |
| 66 | `.Remove(missing)` raises `Err 1` | no-op |
| 67 | `.Keys` is **0-based** | same ✅ |
| 68 | `CompareMode` accepted but **ignored** (always binary) | honoured |
| 69 | `Dim d As New Dictionary` fails on first use | works |
| 70 | `Collection.Item(9)` → `Err 1` | `Err 9` |
| 71 | an unset object → `Err 1` | `Err 91` |
| 72 | `TypeName(Collection/Dictionary)` = `"Object"` | `"Collection"`/`"Dictionary"` |
| 73 | `IsObject(Nothing)` = `True` | same ✅ |

**Why not fix them?** Each would be a behaviour change with a real
regression risk (`Err 1` is the shared out-of-bounds path). They are
locked by tests so the documentation cannot drift from the binary. If
Excel compatibility in this area matters for a user's macro, that is the
time to fix it.

### ⚠️ A stale test found while adding docs

`tests/shell.rs::shell_wait_failure_sets_err_number` still asserted the
**pre-bug-50** behaviour (`exit 7` → `Err 5`). It was last touched at the
`1.0.0` commit and was never updated when bug 50 was fixed in the `misc`
session — so the full suite had been failing since then. Renamed to
`shell_wait_returns_the_exit_code_without_an_error`, asserting `7` and
`Err 0`.

Lesson: **run the whole suite, not just the package you touched.** The
`doc_bugs` package was green the whole time; the breakage was in
`tests/shell.rs`.

### Documentation pages written

`docs/ai/03-sandbox.md`, `04-shell.md`, `05-lint.md`, `06-objects.md` —
~700 lines, closing the four links `llms.txt` and `README.md` had been
advertising as present. Every table entry was executed against the
release binary.

Two corrections to earlier pages fell out of this: `02-cli.md` and
`05-lint.md` both described the lint output format as `CODE:line:`, but
the binary prints `SEVERITY CODE (line N): message`.

