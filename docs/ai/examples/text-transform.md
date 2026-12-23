# Text — clean and reshape strings

> Every string function a "clean this data" macro needs, with the exact
> outputs.

```vba
Option Explicit

Sub Main()
    Dim s As String
    s = "  Hello,   World  "

    Debug.Print "[" & Trim(s) & "]"
    Debug.Print "[" & LTrim(s) & "]"
    Debug.Print "[" & RTrim(s) & "]"
    Debug.Print UCase("abc") & " / " & LCase("ABC")

    Debug.Print "left = " & Left("abcdef", 3)
    Debug.Print "right = " & Right("abcdef", 2)
    Debug.Print "mid = " & Mid("abcdef", 2, 3)
    Debug.Print "rev = " & StrReverse("abc")

    Debug.Print "instr = " & InStr("banana", "na")
    Debug.Print "instrrev = " & InStrRev("banana", "na")

    Dim parts As Variant
    parts = Split("a,b,,c", ",")
    Debug.Print "split count = " & (UBound(parts) - LBound(parts) + 1)
    Debug.Print "empty part = [" & parts(2) & "]"
    Debug.Print "join = " & Join(parts, "|")

    Debug.Print "replace = " & Replace("a-b-c", "-", "+")
    Debug.Print "replace2 = " & Replace("aaaa", "aa", "b")

    Debug.Print "pad = [" & String(3, "x") & "]"
    Debug.Print "space = [" & Space(2) & "]"

    Debug.Print "like1 = " & ("report_2024.csv" Like "*.csv")
    Debug.Print "like2 = " & ("report_2024.csv" Like "report_????.csv")

    Debug.Print "cmp_ci = " & StrComp("abc", "ABC", vbTextCompare)
    Debug.Print "cmp_cs = " & StrComp("abc", "ABC", vbBinaryCompare)
End Sub
```

```
[Hello,   World]
[Hello,   World  ]
[  Hello,   World]
ABC / abc
left = abc
right = ef
mid = bcd
rev = cba
instr = 3
instrrev = 5
split count = 4
empty part = []
join = a|b||c
replace = a+b+c
replace2 = bb
pad = [xxx]
space = [  ]
like1 = True
like2 = True
cmp_ci = 0
cmp_cs = 1
```

## Each line, explained

| Call | Result | Why |
|---|---|---|
| `Trim("  x  ")` | `x` | removes **spaces only** (not tabs/newlines) |
| `Len("abc")` | 3 | characters, not bytes |
| `Left("abcdef", 3)` | `abc` | |
| `Mid("abcdef", 2, 3)` | `bcd` | **1-based** start |
| `InStr("banana", "na")` | **3** | **1-based**, first match |
| `InStrRev("banana", "na")` | **5** | last match, still 1-based |
| `Split("a,b,,c", ",")` | 4 elements | the empty field is **kept** |
| `Replace("aaaa", "aa", "b")` | `bb` | non-overlapping |
| `String(3, "x")` | `xxx` | |
| `StrComp(a, b, vbTextCompare)` | 0 | equal, case-insensitive |
| `StrComp(a, b, vbBinaryCompare)` | **1** | `"abc" > "ABC"` (lowercase is later) |

## Gotchas

- ⚠️ **`Mid`, `InStr`, `InStrRev` are 1-based.** `Mid(s, 0)` raises
  **`Err 5`**, it does not return `s`. `Left(s, -1)` is `Err 5` too.
- ⚠️ **`Trim` removes spaces only.** It does **not** remove tabs, CR,
  LF or non-breaking spaces. For a field from a CSV that may end in
  `\t`, use `Replace` or a loop.
- ⚠️ **`Split` keeps empty fields.** `Split("a,,c", ",")` has three
  elements; `Split("", ",")` has **one** (an empty string), not zero.
  `UBound` of an empty `Split` is `0`.
- **`InStr` returns 0 when not found**, not `-1` and not an error:
  ```vba
  If InStr(s, "needle") = 0 Then Debug.Print "absent"
  ```
- **`InStr(start, s, sub)`** — the 3-argument form is `start` first.
  Passing a comparison as the 3rd argument also works
  (*form by argument type*), see `_FIXED.md` bug 10.
- **`Replace` is case-sensitive by default** (`Option Compare Binary`).
  `Replace("ABC", "a", "x")` leaves it unchanged.
- **`Like` is case-sensitive too**: `"abc" Like "A*"` is `False`.
  `?` is exactly one character; `*` any run; `#` one digit;
  `[a-z]` a range; `[!x]` a negation.
- **`StrComp` returns `-1 / 0 / 1`**, not the raw difference. Do not do
  arithmetic on it beyond `< 0` / `= 0` / `> 0`.
- **`&` is the concatenation operator; `+` never concatenates.** `"a" +
  "b"` raises **`Err 1`**; `"1" + "2"` is `3`.
- **`Format` for numbers**: `Format(x, "0.00")` rounds to 2 places;
  `Format(x, "#,##0")` adds thousands separators.
- ⚠️ **`Format(1.005, "0.00")` gives `1.00`, not `1.01`.** Measured.
  This is **not** a VBA bug — `1.005` has no exact binary representation,
  so it is stored as `1.00499999…` and correctly rounds down. Exactly the
  same happens in Excel. If you need decimal-exact rounding, round the
  value first (`Round`) and accept the same limitation, or use cents
  (multiply by 100, work in Long).
  Verified: `Format(1.005, "0.00")` → `1.00`, `Format(1234567, "#,##0")`
  → `1,234,567`.

## Idioms

```vba
' First word
w = Left(s, InStr(s & " ", " ") - 1)

' Remove every space
s = Replace(s, " ", "")

' Collapse runs of spaces (one pass, no regex)
Do While InStr(s, "  ") > 0
    s = Replace(s, "  ", " ")
Loop

' Pad right to 10
s = s & Space(10 - Len(s))

' Safe split-and-join (normalise separators)
s = Join(Split(s, vbTab), ",")
```

## See also

- `builtins/strings/_all.md` — all 24 string functions
- [csv-processing.md](csv-processing.md) — `Split` in a real loop
- [Operators](../syntax/operators/_all.md) — `&` vs `+`
- `_FIXED.md` bugs 9–17 (the string bugs found while writing this)
