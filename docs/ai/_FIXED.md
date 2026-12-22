# Bugs found and fixed — v1.0.1

Found by executing every example in `docs/ai/` against the binary and
comparing with Excel. **Seven of eight are fixed**; the source of truth
is `tests/doc_bugs.rs` (16 tests).

The goal of this project is to **mirror Excel**, not to be a more
forgiving language. Every bug below was a case where the emulator
disagreed with Excel.

| # | Bug | Status |
|---|---|---|
| 1 | `Hex()` / `Oct()` missing | **FIXED** — `bi_hex`, `bi_oct` |
| 2 | `Val("&H10")` = 0 | **FIXED** — `&H`/`&O` parsed |
| 3 | `CInt(40000)` succeeded | **FIXED** — Err 6 Overflow |
| 4 | wrong error numbers | **FIXED** — 5/6 instead of 1 |
| 5 | `CSng` returns Double | **documented only** — needs a new type |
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

## 5. `CSng()` returns a Double — NOT fixed

| | Emulator | Excel |
|---|---|---|
| `TypeName(CSng(1.5))` | `"Double"` | `"Single"` |
| `VarType(CSng(1.5))` | 5 | 4 |

The value is correct. Fixing the type name needs a `Single` variant or a
type tag, which is architectural. Documented in `csng.md`.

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
cargo test --test doc_bugs   →  16 passed
cargo test                   →  433 passed, 0 failed
```

Every fix was reproduced first, then fixed, then locked down with a test.
