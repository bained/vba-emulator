# CStr

> `CStr(expression) → String`

Converts to a string.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_cstr` |
| **Errors** | none |

## Example

```vba
Debug.Print CStr(1.5)
Debug.Print CStr(True)
Debug.Print CStr(False)
Debug.Print CStr(42)
Debug.Print "[" & CStr(Empty) & "]"
```

```
1.5
True
False
42
[]
```

## Gotchas

- **`CStr(True)` is `"True"`**, not `"-1"`. This is the mirror of
  [`CInt(True)`](../../builtins/math/cint.md) = `-1`. The *value* is -1,
  the *printed form* is the word.
- `CStr(Empty)` is `""`, not `"0"`.
- `CStr` does **not** format numbers — `CStr(1234.5)` is `"1234.5"` with
  no thousands separator and `.` as the decimal point. For formatting use
  [`Format`](format.md).
- For null propagation: `CStr(Null)` returns `"Null"` in the emulator.
  Excel raises `Err 94` (Invalid use of Null). This is a **known
  difference** — see `_FIXED.md`. If you need the null check, test
  `IsNull(x)` before converting.

## See also

- [Format](format.md) — controlled number/date formatting
- [CInt](../math/cint.md) — the `-1` trap
