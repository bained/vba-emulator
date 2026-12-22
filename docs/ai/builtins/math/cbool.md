# CBool

> `CBool(expression) → Boolean`

Converts to `True` or `False`. Any non-zero number is `True`.

| | |
|---|---|
| **Returns** | `Boolean` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_cbool` |

## Example

```vba
Debug.Print CBool(0)
Debug.Print CBool(5)
Debug.Print CBool(-1)
Debug.Print CInt(CBool(-1))
```

```
False
True
True
-1
```

## Gotchas

- The **printed** value is the word `True`/`False`. The **numeric** value
  of `True` is `-1` — see the last line: `CInt(CBool(-1))` is `-1`.
- **Strings are parsed like Excel.** `"True"` → `True`, `"False"` →
  `False` (case-insensitive); numeric strings `"0"` → `False`, `"5"` →
  `True`; **anything else raises `Err 13`** (`CBool("abc")`).
  This was broken in 1.0.0 (every non-numeric string was `True`) and
  fixed in 1.0.1.
- `CBool(Null)` returns `Null`.
- For a numeric argument: `0` → `False`, anything else → `True`.

## See also

- [CInt](cint.md), [CDbl](cdbl.md)


