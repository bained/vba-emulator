# Minute

> `Minute(time) → Integer`

The minute (0–59) of a time.

| | |
|---|---|
| **Returns** | `Integer` 0..59 |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_minute` |
| **Errors** | **13** if the argument is not a date/time |

## Example

```vba
Debug.Print Minute(TimeSerial(14, 5, 9))
Debug.Print Minute(TimeSerial(14, 0, 0))
```

```
5
0
```

## Gotchas

- Minutes, **not** months — despite the `Minute`/`Month` similarity. The
  interval letter for minutes is `"n"` in `DateAdd`/`DateDiff` for the
  same reason (`m` is taken by month).
- For the month number use [`Month`](month.md).

## See also

- [Hour](hour.md), [Second](second.md)
- [Month](month.md) — the other one
