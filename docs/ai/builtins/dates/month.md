# Month

> `Month(date) → Integer`

The month number (1–12) of a date.

| | |
|---|---|
| **Returns** | `Integer` 1..12 |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_month` |
| **Errors** | **13** if the argument is not a date |

## Example

```vba
Debug.Print Month(DateSerial(2024, 3, 15))
Debug.Print Month(DateSerial(2024, 12, 1))
Debug.Print Month(0)
```

```
3
12
12
```

## Gotchas

- **Returns the number**, not the name. For a name use
  [`MonthName`](monthname.md).
- Pass the result to `MonthName` to get `"March"`.
- `Month(0)` is `12` — serial 0 is 1899-12-30.

## See also

- [Year](year.md), [Day](day.md)
- [MonthName](monthname.md) — "March"
