# LCase

> `LCase(string) → String`

Lowercase version.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical for ASCII |
| **Emulator** | `src/builtins.rs` — `bi_lcase` |
| **Errors** | none |

## Example

```vba
Debug.Print LCase("aBc")
Debug.Print LCase("HELLO WORLD")
Debug.Print Len(LCase(""))
```

```
abc
hello world
0
```

## Gotchas

- Returns `""` for empty input.
- **Unicode-aware**: `LCase("Ж")` is `"ж"`.
- `LCase$` is accepted — same function.
- Common idiom: case-insensitive compare with
  `If LCase(a) = LCase(b) Then`, which works in Excel and here.

## See also

- [UCase](ucase.md), [StrComp](strcomp.md)
