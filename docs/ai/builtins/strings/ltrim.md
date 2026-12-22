# LTrim

> `LTrim(string) → String`

Removes leading whitespace.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical for spaces |
| **Emulator** | `src/builtins.rs` — `bi_ltrim` |
| **Errors** | none |

## Example

```vba
Debug.Print "[" & LTrim("  x  ") & "]"
Debug.Print "[" & LTrim("x  ") & "]"
Debug.Print "[" & LTrim("") & "]"
```

```
[x  ]
[x  ]
[]
```

## Gotchas

- Removes **all leading whitespace** (spaces, tabs), like `Trim`.
- Trailing whitespace is untouched — that is `RTrim`.
- `LTrim$` is accepted.

## See also

- [RTrim](rtrim.md), [Trim](trim.md)
