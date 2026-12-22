# Date

> `Date() → Date`

Today's date, with the time part at **midnight**.

| | |
|---|---|
| **Returns** | `Date` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_date` |
| **Errors** | none |

## Example

```vba
Debug.Print Hour(Date)
Debug.Print Minute(Date)
Debug.Print Year(Date) > 2000
```

```
0
0
True
```

## Gotchas

- **Midnight**: `Hour(Date)` is always `0`. Use [`Now`](now.md) to keep
  the time.
- **`Date$` returns a `Date`, not a `String`** — `TypeName(Date$)`
  reports `"Date"`. In Excel, `Date$` returns a string. This is a
  **known difference**: the type suffix is stripped but the value is
  not converted.
- `Date = #2024-01-01#` is a **statement** that changes the current
  date. The emulator accepts it (the assignment succeeds and the value
  changes) — but the change does not persist across runs, since there is
  no session.

## See also

- [Now](now.md) — date and time
- [Time](time.md) — time only

