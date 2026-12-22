# UCase

> `UCase(string) → String`

Uppercase version.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical for ASCII |
| **Emulator** | `src/builtins.rs` — `bi_ucase` |
| **Errors** | none |

## Example

```vba
Debug.Print UCase("aBc")
Debug.Print UCase("hello world")
Debug.Print Len(UCase(""))
```

```
ABC
HELLO WORLD
0
```

## Gotchas

- Returns `""` for empty input.
- **Unicode-aware**: `UCase("ж")` is `"Ж"`.
- `UCase$` (with a type suffix) is accepted — same function.

## See also

- [LCase](lcase.md) — the inverse
