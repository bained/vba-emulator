# Replace

> `Replace(expression, find, replacement[, start[, count[, compare]]]) → String`

Replaces occurrences of `find` with `replacement`.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_replace` |
| **Errors** | none — never raises |

| Argument | Meaning |
|---|---|
| `start` | 1-based character position to begin at (default 1) |
| `count` | maximum replacements; `-1` = all (default) |
| `compare` | `vbBinaryCompare` 0 (default) or `vbTextCompare` 1 |

## Example

```vba
Debug.Print Replace("aXbXc", "X", "-")
Debug.Print Replace("aXbXc", "X", "-", 1, 1)
Debug.Print Replace("aaa", "a", "b", 2)
Debug.Print Replace("aaa", "a", "b", 3)
Debug.Print Replace("Hello", "l", "L", 1, -1, vbTextCompare)
```

```
a-b-c
a-bXc
abb
aab
HeLLo
```

## Gotchas

- **`start` is 1-based.** `start = 2` on `"aaa"` starts replacing from the
  second character, so the first `a` is untouched: `"abb"`.
- **`count` counts replacements, not positions.** `count = 1` replaces
  only the first match after `start`.
- `count = -1` (or omitted) means "all".
- **`vbTextCompare` matches case-insensitively** but preserves the
  original text of everything it does not replace.
- When `find` is empty, the string is returned unchanged.
- ⚠️ **Fixed in 1.0.1:** `start` and `count` were ignored, so
  `Replace("aXbXc", "X", "-", 1, 1)` gave `"a-b-c"` instead of `"a-bXc"`.
  See `_FIXED.md` BUG 9.

## See also

- [InStr](instr.md) — find a position first
- [Split](split.md), [Join](join.md)
- [StrReverse](strreverse.md)
