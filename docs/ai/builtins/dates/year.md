# Year

> `Year(date) → Integer`

The year part of a date.

| | |
|---|---|
| **Returns** | `Integer` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_year` |
| **Errors** | **13** if the argument is not a date |

## Example

```vba
Debug.Print Year(DateSerial(2024, 3, 15))
Debug.Print Year(#1/1/2000#)
```

```
2024
2000
```

## Gotchas

- Works on a `Date` or on a Date **variant** (a `Double` with a serial).
- A wrong argument type raises `Err 13` (Type mismatch), same as Excel.
- `Year(0)` is `1899` — serial 0 is 1899-12-30.

## See also

- [Month](month.md), [Day](day.md)
- [DateSerial](dateserial.md)
