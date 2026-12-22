# TimeSerial

> `TimeSerial(hour, minute, second) → Date`

Builds a time from parts. **Out-of-range parts wrap** modulo 24 hours.

| | |
|---|---|
| **Returns** | `Date` (a time) |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_timeserial` |
| **Errors** | none — values wrap |

## Example

```vba
Debug.Print TimeSerial(14, 5, 9)
Debug.Print CDbl(TimeSerial(6, 0, 0))
Debug.Print CDbl(TimeSerial(12, 0, 0))
Debug.Print CDbl(TimeSerial(0, 90, 0))
Debug.Print CDbl(TimeSerial(25, 0, 0))
```

```
30.12.1899 14:05:09
0.25
0.5
0.0625
0.041666666666666664
```

## Gotchas

- **Wrapping, not erroring.** `TimeSerial(25, 0, 0)` is `01:00`, and
  `TimeSerial(0, 90, 0)` is `01:30`. Excel behaves the same. This is
  *different* from [`TimeValue`](timevalue.md), which **rejects** `"25:00"`.
- `Debug.Print` shows the value through the date formatter, so you see
  `30.12.1899 14:05:09`. Use `Format` for a clean readout.
- Combine with `DateSerial` to build a full timestamp:
  `DateSerial(2024, 1, 1) + TimeSerial(9, 30, 0)`.

## See also

- [DateSerial](dateserial.md) — date parts
- [TimeValue](timevalue.md) — parse from a string (stricter!)
