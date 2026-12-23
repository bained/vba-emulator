# CSng

> `CSng(expression) → Single`

Converts to a 32-bit floating-point number.

| | |
|---|---|
| **Returns** | `Double` in the emulator — see gotcha below |
| **Excel** | returns `Single` (32-bit) |
| **Emulator** | `src/builtins.rs` — `bi_csng` |
| **Errors** | 13 for non-numeric |

## Example

```vba
Debug.Print CSng(1.5)
Debug.Print TypeName(CSng(1.5))
```

```
1.5
Double
```

## Gotchas

- ⚠️ **`TypeName(CSng(x))` is `"Double"`, not `"Single"`.** The value is
  correct; the type name is not. Excel returns `Single`.
  Code that branches on `TypeName(...) = "Single"` will take the wrong
  branch here. `VarType` is also `5` (vbDouble), where Excel gives `4`
  (vbSingle).
- ⚠️ **`CSng` does not reduce precision.** Values that Excel would round
  to 7 significant digits stay full-precision. For most code this is
  invisible; for numeric comparisons near the Single precision limit it
  is not.

## A declared `Single` **does** work (since 1.0.1)

The type name issue above is only about the **expression** `CSng(x)`.
A variable declared `As Single` behaves like Excel:

```vba
Dim s As Single
s = 0.1
Debug.Print s              ' 0.1        (not 0.10000000149011612)
Debug.Print TypeName(s)    ' Single
Debug.Print VarType(s)     ' 4  (vbSingle)
Debug.Print CSng(0.1)      ' 0.1        but TypeName is still Double
```

Three things change for a declared `Single`:

| | `Dim s As Single` | `CSng(x)` expression |
|---|---|---|
| value rounded to `f32` | **yes** | no |
| `TypeName` | **`"Single"`** | `"Double"` |
| `VarType` | **`4`** | `5` |
| `Debug.Print` | **7 significant digits** | full `f64` |

An **expression** built from a `Single` is a `Double` again — which is
also what Excel does for `Single * Integer`:

```vba
Dim s As Single : s = 1.5
Debug.Print TypeName(s * 2)   ' Double
```

### Known gap: the `!` type character

`Dim q!` **is not** a `Single` here. The lexer has no `!` token, so the
suffix is dropped and `q` becomes an untyped Variant:

```vba
Dim q!
q = 1.5
Debug.Print TypeName(q)      ' Double  ← Excel: Single
```

Write `Dim q As Single` instead. (`!` **is** accepted on a numeric
literal: `q = 5!` parses, the value is just not tagged.)

## See also

- [CDbl](cdbl.md) — the same conversion without the type-name issue
- [CInt](cint.md), [CLng](clng.md)
- `constants/vb-enums.md` — `vbSingle` = 4


