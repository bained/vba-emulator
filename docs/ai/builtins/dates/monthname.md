# MonthName

> `MonthName(month[, abbreviate]) → String`

The name of a month.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_monthname` |
| **Errors** | **5** if `month` is outside 1..12; 13 for a non-number |

## Example

```vba
Debug.Print MonthName(3)
Debug.Print MonthName(3, True)
Debug.Print MonthName(12, True)
```

```
March
Mar
Dec
```

## Gotchas

- **`month` must be 1..12.** Anything else raises `Err 5`, like Excel.
  ⚠️ **Fixed in 1.0.1**: the error number was `1`. See `_FIXED.md`.
- `abbreviate = True` gives three letters.
- To name the month of a **date**, nest:
  `MonthName(Month(d))`. There is no shortcut.
- Names are **English**, not the locale's. A Bulgarian Excel would return
  `март`. Documented difference.

## See also

- [Month](month.md) — the number
- [WeekdayName](weekdayname.md) — the weekday equivalent
