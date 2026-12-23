# Dir

> `Dir[(pathname[, attributes])] → String`

Returns the first matching file name; subsequent calls with **no
argument** return the next one.

| | |
|---|---|
| **Returns** | `String` — a file name, or `""` when exhausted |
| **Excel** | identical for `pathname`; `attributes` is **ignored** by the emulator |
| **Emulator** | `src/files.rs` — `FileTable::dir` (state in `dir_state`) |
| **Errors** | `Err 52` when the pattern points outside the sandbox |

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

## What counts as a match

Only **files** with names matching the pattern. Measured behaviour:

| Pattern | Files in the folder | `Dir` returns (in order) |
|---|---|---|
| `*.txt` | `a.txt`, `b.txt`, `c.log` | `a.txt`, `b.txt` |
| `ab?.txt` | `ab1.txt`, `ab12.txt` | `ab1.txt` only — `?` is **exactly one** character |
| `bt_a*1.txt` | `bt_a1.txt`, `bt_aa1.txt`, `bt_aaa1.txt` | all three — the `*` **backtracks** |
| `*.TXT` | `ab1.txt`, `ab12.txt`, `Mixed.Dat` | `ab1.txt`, `ab12.txt` — case-**in**sensitive |
| `*.dat` | `Mixed.Dat` | `Mixed.Dat` |
| `no_such.*` | — | `""` |

Only **files** are returned. Directories need the `attributes` argument,
which is **not implemented** (see the limitation below).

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
- **The names are sorted**, case-insensitively — the same order Explorer
  shows. That is why `Dir` returns `a.txt` before `B.txt` before `c.txt`
  no matter how the filesystem stores them.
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
- **`Dir` after a file is written** is fine: `Open … For Output` creates
  the file at once, so `Dir` sees it immediately (measured in Excel and
  in the emulator).
- **Sandbox:** the pattern is resolved like any other path. Under the
  default sandbox it only sees `%TEMP%\vba_sandbox`. An absolute path
  outside it raises `Err 52`.

## Known limitations

| Feature | Emulator | Excel |
|---|---|---|
| `attributes` (2nd argument) | **ignored** — `Dir("*", vbDirectory)` lists only files | includes folders when `vbDirectory` is given |
| `Dir` with a **directory** name (`Dir("sub")`) | `""` (directories are not listed) | returns `sub` |
| Volume label | not supported | `vbVolume` |

⚠️ **`attributes` is accepted but does nothing.** A macro that relies on
`Dir(path, vbDirectory)` to walk folders will silently see only files.
Collect folders another way.

## See also

- [FileLen](filelen.md), [FileDateTime](filedatetime.md), [GetAttr](getattr.md)
- `Open ... For Input` — the statements page for reading a file

