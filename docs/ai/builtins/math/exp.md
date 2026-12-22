# Exp

> `Exp(number) → Double`

`e` raised to a power. The inverse of [`Log`](log.md).

| | |
|---|---|
| **Returns** | `Double` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_exp` |
| **Errors** | **6** (Overflow) when the result exceeds Double range |

## Example

```vba
Debug.Print Exp(0)
Debug.Print Exp(1)
Debug.Print Exp(2)
```

```
1
2.718281828459045
7.38905609893065
```

## Gotchas

- `Exp` uses **base e**, not base 10. For base 10 use `10 ^ x`.
- `Exp(Log(x))` returns `x` up to floating-point error. `Exp(Log(1000))`
  is `999.9999999999998`, not `1000`. Round before printing.
- ⚠️ `Exp(1000)` raises **`Err 6`** (Overflow), like Excel. (1.0.0 returned
  `Infinity` with no error; fixed in 1.0.1.) The limit is about
  `x > 709.78`.

## See also

- [Log](log.md) — natural logarithm (inverse)

