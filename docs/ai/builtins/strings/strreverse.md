# StrReverse

> `StrReverse(string) → String`

Reverses the characters.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_strreverse` |
| **Errors** | none |

## Example

```vba
Debug.Print StrReverse("abc")
Debug.Print StrReverse("Hello")
Debug.Print Len(StrReverse(""))
```

```
cba
olleH
0
```

## Gotchas

- Works on **characters**, not bytes, so Cyrillic reverses correctly.
- `StrReverse("")` is `""`.
- Common idiom: palindrome test
  `If s = StrReverse(s) Then ...`. Note that `StrComp` with
  `vbTextCompare` is needed if case matters.

## See also

- [StrComp](strcomp.md)
- [Replace](replace.md)
