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
- Because the emulator uses `Double` throughout, `CSng` does **not**
  reduce precision. Values that Excel would round to 7 significant
  digits stay full-precision. For most code this is invisible; for
  numeric comparisons near the Single precision limit it is not.

## See also

- [CDbl](cdbl.md) — the same conversion without the type-name issue
- [CInt](cint.md), [CLng](clng.md)

