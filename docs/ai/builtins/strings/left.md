# Left

> `Left(string, length) → String`

The first `length` characters.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_left` |
| **Errors** | **5** if `length < 0` |

## Example

```vba
Debug.Print "[" & Left("Hello", 2) & "]"
Debug.Print "[" & Left("Hi", 5) & "]"
Debug.Print "[" & Left("Hello", 0) & "]"
```

```
[He]
[Hi]
[]
```

## Gotchas

- **Non-destructive**: if `length` exceeds the string length, the whole
  string is returned — **no error**. `Left("Hi", 5)` is `"Hi"`.
- `length = 0` returns `""`.
- ⚠️ **Fixed in 1.0.1:** `Left("Hello", -1)` used to return `""`
  silently. Excel raises **Err 5**, and so does the emulator now.
  See `_FIXED.md` BUG 13.

- Counts **characters**, not bytes. Verified: a 5-character Cyrillic
  string built with `ChrW` has `Len = 5`, and `Left(s, 2)` returns the
  first two characters correctly. No byte-level slicing.

## See also

- [Right](right.md), [Mid](mid.md)
- [Len](len.md)

