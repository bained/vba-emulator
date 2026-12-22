# Sqr

> `Sqr(number) → Double`

Square root.

| | |
|---|---|
| **Returns** | `Double` (always floating point) |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_sqr` |
| **Errors** | **5** (Invalid procedure call) for a negative argument |

## Example

```vba
Debug.Print Sqr(16)
Debug.Print Sqr(2)
Debug.Print Sqr(0)
```

```
4
1.4142135623730951
0
```

## Gotchas

- `Sqr(-1)` raises **`Err 5`** — the same number Excel uses. (1.0.0 raised
  `Err 1`; fixed in 1.0.1.)
- The result is always `Double`.
- `Sqr` is more accurate than `x ^ 0.5` for the same value.
- Guard with `If x >= 0 Then` if a negative is possible.

## See also

- [Exp](exp.md), [Log](log.md)


