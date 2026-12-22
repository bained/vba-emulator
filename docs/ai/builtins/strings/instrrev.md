# InStrRev

> `InStrRev(string1, string2[, start[, compare]]) → Long`

Searches **from the end** and returns the 1-based position, or `0`.

| | |
|---|---|
| **Returns** | `Long` (1-based position, or 0) |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_instrrev` |
| **Errors** | **5** if `start = 0` (Invalid procedure call) |

## Example

```vba
Debug.Print InStrRev("aaa", "a")
Debug.Print InStrRev("aaa", "a", 2)
Debug.Print InStrRev("aaa", "a", 1)
Debug.Print InStrRev("Hello", "z")
```

```
3
2
1
0
```

## Gotchas

- **`start` is the THIRD argument**, unlike `InStr` where it is first.
  `InStrRev(s, sub, start)` — the reverse argument order catches people
  (and AIs) out.
- `start` is 1-based and limits the **end** of the search window: with
  `start = 2` only the first two characters are searched.
- `start = -1` or omitted means "from the end". Any negative value is
  treated as "from the end".
- `start = 0` raises **`Err 5`**, like Excel.
- ⚠️ **Fixed in 1.0.1:** `start` was ignored entirely, so
  `InStrRev("aaa", "a", 2)` returned `3` instead of `2`. See `_FIXED.md`.

## See also

- [InStr](instr.md) — search forward (argument order differs!)
- [Replace](replace.md)
