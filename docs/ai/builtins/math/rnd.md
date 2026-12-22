# Rnd

> `Rnd[(number)] → Single`

A pseudo-random number in `[0, 1)`. The argument selects the mode.

| | |
|---|---|
| **Returns** | a float in `[0, 1)` |
| **Excel** | same range; **different sequence** (different algorithm) |
| **Emulator** | `src/interp.rs` — `bi_rnd` with `RndState` |

| Argument | Behaviour |
|---|---|
| omitted or `> 0` | next number in the sequence |
| `0` | the **previous** number again (no advance) |
| `< 0` | **re-seeds** from that number, then returns the first value |

## Example

```vba
Randomize 42
Debug.Print Rnd
Debug.Print Rnd(0)
Debug.Print Rnd(0)
Debug.Print Rnd(-1)
```

```
0.9511181633377785
0.9511181633377785
0.9511181633377785
0.27918877750289794
```

## Gotchas

- **`Rnd` alone and `Rnd` with no parentheses are different parse paths
  but the same result.** `x = Rnd` works — a built-in with no parentheses
  is invoked. (This was a bug fixed in 1.0.0; if you saw `Empty`, you
  had an older build.)
- `Rnd(0)` **repeats the last number**. It does not return zero. A
  common mistake is `Rnd(0)` thinking it means "seed 0".
- `Rnd(-1)` **re-seeds** and returns the first value. It is not "the
  negative branch".
- To get an integer in `1..N`: `Int(Rnd * N) + 1`. To get `0..N-1`:
  `Int(Rnd * N)`.
- ⚠️ The sequence does **not** match Excel's, even with `Randomize n`.
  Use it for reproducible *tests within the emulator*, not for
  reproducing an Excel macro's output.

## See also

- [Randomize](randomize.md) — seed the generator
- [Int](int.md) — for the `Int(Rnd * N)` pattern
