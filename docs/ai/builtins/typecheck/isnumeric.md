# IsNumeric

> `IsNumeric(expression) → Boolean`

`True` if the value can be converted to a number.

| | |
|---|---|
| **Returns** | `Boolean` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_isnumeric` |
| **Errors** | none |

## Example

```vba
Debug.Print IsNumeric(5)
Debug.Print IsNumeric("5")
Debug.Print IsNumeric("5.5")
Debug.Print IsNumeric("abc")
Debug.Print IsNumeric("")
Debug.Print IsNumeric(True)
Debug.Print IsNumeric(Null)
Debug.Print IsNumeric(Empty)
```

```
True
True
True
False
False
True
False
True
```

## Gotchas

- **`IsNumeric(True)` is `True`** — a Boolean converts to a number
  (-1). Surprising but correct.
- **`IsNumeric(Null)` is `False`**, `IsNumeric(Empty)` is `True`.
  `Empty` is 0; `Null` is "no value".
- **`IsNumeric("")` is `False`** — an empty string is not a number.
- Accepts a comma as a decimal separator, like `CDbl` (`IsNumeric("1,5")`
  is `True`).
- Does **not** accept `"&H10"`; use [`Val`](../math/val.md) if you need
  that. (Val accepts hex since 1.0.1.)

## See also

- [IsDate](isdate.md) — the date equivalent
- [CDbl](../math/cdbl.md) — the conversion itself
- [IsEmpty](isempty.md), [IsNull](isnull.md)
