# String functions — all of them

| Function | Signature | Short |
|---|---|---|
| [Asc](asc.md) | `Asc(s)` | first char as ANSI code |
| [AscW](ascw.md) | `AscW(s)` | first char as Unicode code |
| [Chr](chr.md) | `Chr(n)` | char from code 0..255 |
| [ChrW](chrw.md) | `ChrW(n)` | char from Unicode code |
| [CStr](cstr.md) | `CStr(x)` | to String |
| [Format](format.md) | `Format(x[, fmt])` | number/date formatting |
| [InStr](instr.md) | `InStr([start,] s, sub[, cmp])` | find substring |
| [InStrRev](instrrev.md) | `InStrRev(s, sub[, start[, cmp]])` | find from the end |
| [Join](join.md) | `Join(a[, delim])` | array to string |
| [LCase](lcase.md) | `LCase(s)` | lowercase |
| [Left](left.md) | `Left(s, n)` | first n chars |
| [Len](len.md) | `Len(x)` | length |
| [LTrim](ltrim.md) | `LTrim(s)` | trim left |
| [Mid](mid.md) | `Mid(s, start[, len])` | substring |
| [Replace](replace.md) | `Replace(s, find, repl[, start[, count[, cmp]]])` | replace |
| [Right](right.md) | `Right(s, n)` | last n chars |
| [RTrim](rtrim.md) | `RTrim(s)` | trim right |
| [Space](space.md) | `Space(n)` | n spaces |
| [Split](split.md) | `Split(s[, delim[, limit[, cmp]]])` | string to array |
| [StrComp](strcomp.md) | `StrComp(a, b[, cmp])` | compare |
| [String](string.md) | `String(n, ch)` | repeat char |
| [StrReverse](strreverse.md) | `StrReverse(s)` | reverse |
| [Trim](trim.md) | `Trim(s)` | trim both |
| [UCase](ucase.md) | `UCase(s)` | uppercase |

## The traps, in one place

```
Left(s, -1)              -> Err 5   (used to return "")
Right(s, -1)             -> Err 5
Mid(s, 0)                -> Err 5   (used to return s)
Mid(s, 2, -1)            -> Err 5
Len(Null)                -> Null    (not 0)
Asc("")                  -> Err 5   (used to return 0)
Chr(300)                 -> Err 5   (used to return the Unicode char)
Space(-1)                -> Err 5
String(-1, "x")          -> Err 5
String(3, 65)            -> "AAA"   (a NUMBER is a code, not a digit)
InStr("a","b","c")       -> form chosen by FIRST ARG TYPE
InStrRev(s, sub, 0)      -> Err 5
Split("")                -> one empty element, not an empty array
Split(s, ",", 2)         -> 2 ELEMENTS, not 2 splits
Join(a)                  -> space is the default delimiter
Trim                     -> strips all whitespace, not just spaces
```

## Common idioms

```vba
' Trim both ends and collapse to no whitespace
s = Trim(s)

' Case-insensitive compare
If StrComp(a, b, vbTextCompare) = 0 Then

' Last path segment
p = "C:\tmp\file.txt"
i = InStrRev(p, "\")
name = Mid(p, i + 1)            ' file.txt

' Strip a known suffix
If Right(s, 4) = ".txt" Then s = Left(s, Len(s) - 4)

' Quote a CSV field
If InStr(f, ",") > 0 Then f = """" & Replace(f, """", """""") & """"
```

## Differences from Excel

| Function | Difference |
|---|---|
| `Len` | typed **variable** returns the digit count, not the storage size (`Len(expression)` is correct) |
| `CStr(Null)` | returns `"Null"`; Excel raises `Err 94` |
| `Asc` | above 127 returns the Unicode code point; Excel uses the ANSI code page |
| `Format` `"Currency"` | uses `$`; Excel uses the locale's symbol |
| `Format` named dates | fixed English form; Excel uses the locale |

Everything else matches, including the error numbers. Those were wrong
in v1.0.0 — see `_FIXED.md`.
