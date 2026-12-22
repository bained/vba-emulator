# StrComp

> `StrComp(string1, string2[, compare]) → Long`

Compares two strings: `-1`, `0` or `1`.

| | |
|---|---|
| **Returns** | `-1` if string1 < string2, `0` if equal, `1` if string1 > string2 |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_strcomp` |
| **Errors** | none |

## Example

```vba
Debug.Print StrComp("a", "a")
Debug.Print StrComp("a", "b")
Debug.Print StrComp("b", "a")
Debug.Print StrComp("A", "a")
Debug.Print StrComp("A", "a", vbTextCompare)
```

```
0
-1
1
-1
0
```

## Gotchas

- **`StrComp("A", "a")` is `-1`** (case-sensitive, `A` < `a` in binary
  comparison). For a case-insensitive compare pass `vbTextCompare`.
- Unlike `InStr`, the `compare` argument is the **third** positional
  argument here, not a separate form.
- `vbBinaryCompare = 0` (default), `vbTextCompare = 1`.
- For an equality test `If StrComp(a, b) = 0 Then` is equivalent to
  `If a = b Then`. Prefer `=` for readability unless you need the
  ordering.

## See also

- [InStr](instr.md)
- [UCase](ucase.md), [LCase](lcase.md) — case folding before compare
