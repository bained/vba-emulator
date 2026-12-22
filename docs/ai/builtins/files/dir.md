# Dir

> `Dir[(pathname[, attributes])] → String`

Returns the first matching file name; subsequent calls with **no
argument** return the next one.

| | |
|---|---|
| **Returns** | `String` — a file name, or `""` when exhausted |
| **Excel** | identical |
| **Emulator** | `src/interp.rs` — `"dir"` |
| **Errors** | none — an empty result means "no more" |

## Example

```vba
' Assumes a.txt and b.txt exist in the current folder
Debug.Print Dir("*.txt")
Debug.Print Dir
Debug.Print Dir
Debug.Print "[" & Dir & "]"
```

```
a.txt
b.txt
[]
```

## Gotchas

- **The two forms are different functions.** `Dir("*.txt")` **starts a
  new search**. `Dir` with **no arguments** continues the current one.
  Mixing them resets the iteration unexpectedly.
- **`""` means "no more matches"** — not an error. Always loop with:
  ```vba
  Dim f As String
  f = Dir("*.txt")
  Do While f <> ""
      Debug.Print f
      f = Dir
  Loop
  ```
- `Dir` returns the **name only**, not the path. Prefix it yourself:
  `folder & "\" & Dir(...)`.
- **Do not call another `Dir` inside the loop** — it resets the
  iteration and you get an infinite loop or a truncated list. If you
  need a nested listing, collect the names into an array first:
  ```vba
  Dim names() As String, n As Long
  ReDim names(0 To 0)
  Dim f As String
  f = Dir("*.txt")
  Do While f <> ""
      names(n) = f
      n = n + 1
      ReDim Preserve names(0 To n)
      f = Dir
  Loop
  ```
- `attributes` accepts the `vb*` flags (`vbDirectory` to include
  folders). Bitwise: `Dir("*", vbDirectory Or vbHidden)`.
- **Sandbox:** the pattern is resolved like any other path. Under the
  default sandbox it only sees `%TEMP%\vba_sandbox`.

## See also

- [FileLen](filelen.md), [FileDateTime](filedatetime.md), [GetAttr](getattr.md)
- `Open ... For Input` — the statements page for reading a file
