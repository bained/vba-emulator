# RTrim

> `RTrim(string) → String`

Removes trailing whitespace.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical for spaces |
| **Emulator** | `src/builtins.rs` — `bi_rtrim` |
| **Errors** | none |

## Example

```vba
Debug.Print "[" & RTrim("  x  ") & "]"
Debug.Print "[" & RTrim("  x") & "]"
Debug.Print "[" & RTrim("") & "]"
```

```
[  x]
[  x]
[]
```

## Gotchas

- Removes **all trailing whitespace**, like `Trim`.
- Leading whitespace is untouched — that is `LTrim`.
- `RTrim$` is accepted.
- **`RTrim` does not trim a trailing NUL** — relevant for fixed-length
  strings in UDTs, where the padding is not whitespace.

## See also

- [LTrim](ltrim.md), [Trim](trim.md)
