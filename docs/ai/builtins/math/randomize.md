# Randomize

> `Randomize [number]`

Seeds the random-number generator. Without it, [`Rnd`](rnd.md) starts
from a fixed seed, so a program produces the same sequence every run.

| | |
|---|---|
| **Returns** | nothing (it is a statement, but callable as `Randomize n`) |
| **Excel** | identical semantics |
| **Emulator** | `src/interp.rs` — handled alongside `bi_rnd` |

## Example

```vba
Randomize 42
Debug.Print Rnd
Debug.Print Rnd
Randomize 42
Debug.Print Rnd
```

```
0.9511181633377785
0.29713208089170984
0.9511181633377785
```

## Gotchas

- **The same seed gives the same sequence.** That is the point: it makes
  test output reproducible. `Randomize 42` twice starts the same run.
- `Randomize` without an argument seeds from the clock, so the sequence
  differs on every run — this breaks reproducible tests. Use a fixed
  seed in tests.
- In Excel the default (no `Randomize`, no `Rnd n`) already uses a
  fixed seed. In the emulator, [`Rnd`](rnd.md) without `Randomize` also
  starts from a fixed seed. Both are deterministic.
- The generator is **not** the same algorithm as Excel's, so the exact
  numbers differ even for the same seed. Use `Randomize` for
  reproducibility *within* this tool, not for matching Excel bit-for-bit.

## See also

- [Rnd](rnd.md) — the random number itself
