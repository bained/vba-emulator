# `vb*` enums — VarType, compare, Err

> Numeric `vb*` constants that are **not** colours, MsgBox styles, dates
> or file attributes. Those have their own files.

| Constant | Value | Used by |
|---|---|---|
| `vbObjectError` | **-2147221504** | `Err.Raise` for user-defined errors |

## `VarType` — the type codes

| Constant | Value | `TypeName` of such a value |
|---|---|---|
| `vbEmpty` | **0** | `Empty` |
| `vbNull` | 1 | `Null` |
| `vbInteger` | 2 | `Integer` |
| `vbLong` | **3** | `Long` |
| `vbSingle` | 4 | `Single` |
| `vbDouble` | **5** | `Double` |
| `vbCurrency` | 6 | `Currency` |
| `vbDate` | **7** | `Date` |
| `vbString` | **8** | `String` |
| `vbObject` | 9 | `Object` |
| `vbError` | 10 | `Error` |
| `vbBoolean` | **11** | `Boolean` |
| `vbVariant` | 12 | `Variant` |
| `vbDataObject` | 13 | — |
| `vbDecimal` | 14 | `Decimal` |
| `vbByte` | **17** | `Byte` |
| `vbArray` | **8192** | added to a type, not a type |

## Example

```vba
Sub Main()
    Debug.Print vbEmpty
    Debug.Print TypeName(1)
    Debug.Print VarType(1)
    Debug.Print TypeName(1.5)
    Debug.Print VarType(1.5)
    Debug.Print TypeName("x")
    Debug.Print VarType("x")
    Debug.Print TypeName(True)
    Debug.Print VarType(True)
    Debug.Print TypeName(Empty)
    Debug.Print VarType(Null)
End Sub
```

```
0
Long
3
Double
5
String
8
Boolean
11
Empty
1
```

## Gotchas

- ⚠️ **`TypeName(1)` is `Long`, not `Integer`.** Measured. The emulator
  has no separate 16-bit `Integer` value — every integer is a `Long`, so
  `VarType(1)` is **3**, never 2. In Excel a literal that fits in 16 bits
  is an `Integer` (`TypeName(1)` = `"Integer"`, `VarType(1)` = 2).

  This is the emulator's documented limitation (it is the same reason
  `Hex(-1&)` gives `"FFFF"` — see `math/hex.md`). **Do not write code
  that depends on `TypeName(n) = "Integer"`,** and `VarType(n) = vbInteger`
  will be `False` here.

  ```vba
  Dim i As Integer
  i = 1
  Debug.Print TypeName(i)   ' Long  ← Excel: Integer
  Debug.Print VarType(i)    ' 3     ← Excel: 2
  ```

- **`vbArray` is a bit, not a value.** `VarType(Array(1))` is
  `8192 + 12 = 8204` (array of Variant). Test the bit:
  ```vba
  If VarType(a) And vbArray Then Debug.Print "is an array"
  ```
  The emulator always reports `8204` for a typed array — see
  `arrays/_all.md`.
- **`vbEmpty` (0) is not `vbNull` (1).** `Empty` is an uninitialised
  Variant; `Null` is a deliberate "no value". `IsEmpty` vs `IsNull`.
- **`vbCurrency` (6) and `vbDecimal` (14) are never returned** — there is
  no such type.
- **`vbSingle` (4) is returned for a variable declared `As Single`.**
  ```vba
  Dim s As Single : s = 1.5
  Debug.Print VarType(s)          ' 4  (vbSingle)  ← as in Excel
  Debug.Print VarType(CSng(1.5))  ' 5  (vbDouble)  ← documented gap
  ```
  The declared type wins for a **variable**; `CSng` on an **expression**
  still returns a `Double` here (see `math/csng.md`). `Dim q!` — the `!`
  type character — is **not** recognised, so `q` is an untyped Variant.
- **The constants themselves are `Long`** — `TypeName(vbYesNo)` is
  `Long`, `VarType(vbYesNo)` is 3.

## Compare method

| Constant | Value | Meaning |
|---|---|---|
| `vbBinaryCompare` | **0** | case-sensitive (the default) |
| `vbTextCompare` | **1** | case-insensitive |
| `vbDatabaseCompare` | 2 | locale/database collation |

Used by `InStr`, `StrComp`, `Replace`, `Split`, `InStrRev` and `Like`
(`Option Compare`).

```vba
Debug.Print InStr(1, "ABC", "b", vbBinaryCompare)   ' 0 — not found
Debug.Print InStr(1, "ABC", "b", vbTextCompare)     ' 2 — found
```

⚠️ **Without `Option Compare Text`, VBA's default is binary**
(case-sensitive). The emulator follows that.

## `vbObjectError`

The base for **user-defined** errors, so they do not collide with
system errors:

```vba
Err.Raise vbObjectError + 513, "MyProj.MyObject", "Business rule violated"
Debug.Print Err.Number   ' -2147220991  (= vbObjectError + 513)
```

`-2147221504` is `0x80040000` read as a signed 32-bit integer. Microsoft:
*"When setting the Number property to your own error code in a class
module, you add your error code number to the vbObjectError constant."*

- Error numbers `0–512` are reserved for the system.
- `513–65535` are yours — **but** you add them to `vbObjectError`, so
  `Err.Number` is a large negative number.
- The emulator reproduces this exactly: `vbObjectError + 513` →
  `-2147220991` (verified in `integration.rs::vb_object_error_constant`).

## See also

- [vb-msgbox.md](vb-msgbox.md) — MsgBox **results** (`vbOK`, `vbYes`…)
- [vb-date.md](vb-date.md) — `vbSunday` … `vbSaturday`, `vbUseSystem`
- [vb-files.md](vb-files.md) — file attributes
- [vb-color.md](vb-color.md) — colours
- `typecheck/vartype.md` — the function that returns these codes
