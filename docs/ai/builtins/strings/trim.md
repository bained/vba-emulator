# Trim

> `Trim(string) → String`

Removes **spaces** from both ends.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_trim` |
| **Errors** | none |

## Example

```vba
Debug.Print "[" & Trim("  x  ") & "]"
Debug.Print "[" & Trim("") & "]"
Debug.Print "[" & Trim("   ") & "]"
Debug.Print "[" & Trim("a b") & "]"
```

```
[x]
[]
[]
[a b]
```

## Gotchas

- Removes **all leading/trailing whitespace** — spaces, tabs, newlines —
  not just spaces. Verified: `Trim(vbTab & "x" & vbTab)` is `"x"`.
- A leading `Chr(0)` is **not** removed (verified: `Len(Trim(Chr(0) & "x"))`
  is `2`). Excel strips it; this is a minor difference.
- Internal whitespace is preserved: `Trim("a b")` is `"a b"`.
- `Trim$` is accepted — same function.

## See also

- [LTrim](ltrim.md), [RTrim](rtrim.md)

