# CDbl

> `CDbl(expression) → Double`

Converts to a 64-bit floating-point number.

| | |
|---|---|
| **Returns** | `Double` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_cdbl` |
| **Errors** | 13 for a string that is not a number |

## Example

```vba
Debug.Print CDbl("3.5")
Debug.Print CDbl(True)
Debug.Print CDbl(7)
```

```
3.5
-1
7
```

## Gotchas

- **`CDbl(True)` is `-1`**, consistent with `CInt(True)`.
- `CDbl` accepts a `.` decimal separator. A **comma** is also accepted as
  a decimal separator (`"1,5"` → `1.5`) — see `src/value.rs` and the
  `comma_only_is_decimal_documented_limitation` test. This is a
  **documented limitation**: `"1,234"` parses as `1.234`, not `1234`.
  Do not use `CDbl` to parse thousands-separated numbers; strip the
  separators first.
- Use `CDbl` to force floating-point division: `a / b` already returns
  a Double in VBA, so this is rarely needed for that.

## See also

- [CSng](csng.md), [CInt](cint.md), [CLng](clng.md)
