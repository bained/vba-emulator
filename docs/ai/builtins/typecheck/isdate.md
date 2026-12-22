# IsDate

> `IsDate(expression) → Boolean`

`True` if the value can be converted to a date.

| | |
|---|---|
| **Returns** | `Boolean` |
| **Excel** | identical for the formats the parser accepts |
| **Emulator** | `src/builtins.rs` — `bi_isdate` |
| **Errors** | none |

## Example

```vba
Debug.Print IsDate("2024-03-15")
Debug.Print IsDate("abc")
Debug.Print IsDate(#1/1/2024#)
Debug.Print IsDate(Null)
Debug.Print IsDate(Empty)
Debug.Print IsDate(5)
```

```
True
False
True
False
False
```

## Gotchas

- **`IsDate(5)` is `False`** — a number is not automatically a date.
  (In Excel, `CDate(5)` works, but `IsDate(5)` is still `False` because
  the test is about a **recognisable date**, not a serial.)
- `IsDate(Null)` and `IsDate(Empty)` are both `False`.
- The same formats as [`DateValue`](../dates/datevalue.md) are accepted;
  month names are **not** parsed.
- `IsDate` does **not** raise — that is the point.

## See also

- [IsNumeric](isnumeric.md) — the number equivalent
- [CDate](../dates/cdate.md) — the conversion itself
- [DateValue](../dates/datevalue.md)
