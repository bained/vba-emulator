# Now

> `Now() → Date`

The current date **and** time.

| | |
|---|---|
| **Returns** | `Date` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_now` |
| **Errors** | none |

## Example

```vba
Debug.Print TypeName(Now)
Debug.Print IsDate(Now)
Debug.Print Year(Now) > 2000
```

```
Date
True
True
```

(the exact value depends on when you run it)

## Gotchas

- Returns a `Date` with both parts. Use [`Date`](date.md) for just the
  date, [`Time`](time.md) for just the time.
- **Not deterministic** — every call returns a slightly different value.
  Never assert on `Now` in a test; assert on `Year(Now) > 2000` or a range.
- For a reproducible timestamp in tests, build it with `DateSerial`.

## See also

- [Date](date.md), [Time](time.md), [Timer](timer.md)
