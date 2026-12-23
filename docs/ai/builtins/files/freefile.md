# FreeFile

> `FreeFile[(rangenumber)] → Integer`

The next file number that is **not in use**, for `Open ... As #n`.

| | |
|---|---|
| **Returns** | `Integer` — the smallest free file number |
| **Excel** | identical for the no-argument form; `rangenumber` is ignored |
| **Emulator** | `src/files.rs` — `FileTable::free_file` |
| **Errors** | none |

## Example

```vba
Sub Main()
    Dim a As Integer, b As Integer
    a = FreeFile
    Debug.Print a            ' 1 — nothing is open
    Open "one.txt" For Output As #a
    b = FreeFile
    Debug.Print b            ' 2 — 1 is taken
    Close #a
    Debug.Print FreeFile     ' 1 — free again
    Close
End Sub
```

```
1
2
1
```

## Gotchas

- **Always use `FreeFile` instead of a literal `#1`.** Two procedures
  that both open `#1` will collide with `Err 55` (`File already open`).
- **A closed number becomes free again.** `FreeFile` scans `1..511` and
  returns the first gap, so the number you just closed is reused.
- **Take the number BEFORE `Open`.** `Open "x" For Output As #FreeFile`
  is legal VBA but confusing; assign it first:
  ```vba
  Dim f As Integer
  f = FreeFile
  Open "x.txt" For Output As #f
  ```
  The idiom in every VBA book is exactly this pair of lines.
- **`FreeFile(1)`** (the `rangenumber` form, for numbers 256–511) is
  **accepted and ignored** — the emulator always returns from `1..511`.
  A macro that needs 300+ file handles will still work; it just will not
  get a number in the high range.
- FreeFile needs no open file and cannot fail. `Close` with no argument
  closes everything, after which `FreeFile` is `1` again.

## See also

- [EOF](eof.md), [LOF](lof.md), [Loc](loc.md) — they all take the number
  that `FreeFile` gave you
