# Timer

> `Timer() → Single`

Seconds elapsed since midnight (0 to 86399.99…).

| | |
|---|---|
| **Returns** | `Single` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_timer` |
| **Errors** | none |

## Example

```vba
Debug.Print Timer >= 0
Debug.Print Timer < 86400
```

```
True
True
```

## Gotchas

- Seconds since **midnight**, not since program start.
- Resets to 0 at midnight — a `Timer`-based stopwatch that spans
  midnight produces a negative elapsed time. Excel has the same flaw.
- Fractional seconds are included (it is a `Single`).
- For elapsed time within a short window:
  `t0 = Timer : ... : Debug.Print Timer - t0`.

## See also

- [Time](time.md), [Now](now.md)
