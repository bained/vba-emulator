# CDate

> `CDate(expression) → Date`

Converts to a `Date`. Unlike `DateValue`/`TimeValue`, it **keeps both**
the date and the time.

| | |
|---|---|
| **Returns** | `Date` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_cdate` |
| **Errors** | **13** if the expression is not a date |

## Example

```vba
Debug.Print CDbl(CDate("2024-03-15"))
Debug.Print CDbl(CDate("15:30"))
Debug.Print CDbl(CDate("2024-03-15 10:30"))
```

```
45366
0.6458333333333334
45366.4375
```

## Gotchas

- **Keeps both parts.** `CDate("2024-03-15 10:30")` is `45366.4375`,
  while `DateValue` on the same string gives `45366` and `TimeValue`
  gives `0.4375`.
- A time-only string parses to a **serial below 1** (`0.6458…` for 15:30).
- `CDate("not a date")` raises `Err 13`, same as Excel. ⚠️ **Fixed in
  1.0.1**: the error number was `1`.
- **A numeric string does NOT convert.** `CDate("45366")` raises
  `Err 13` — only a real date format is parsed. A **number**
  (`CDate(45366)`) does convert to the serial, so cast first if you have
  a numeric string: `CDate(CDbl(s))`.

## See also

- [DateValue](datevalue.md) — date only
- [TimeValue](timevalue.md) — time only
- [DateSerial](dateserial.md) — no parsing

