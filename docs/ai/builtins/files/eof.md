# EOF

> `EOF(filenumber) → Boolean`

Returns `True` when the read position of an **open** file has reached the
end.

| | |
|---|---|
| **Returns** | `Boolean` — `True` at end of file |
| **Excel** | identical |
| **Emulator** | `src/files.rs` — `FileTable::eof` |
| **Errors** | `Err 52` for a file number that is not open |

## Example

```vba
Sub Main()
    Dim f As Integer, s As String
    f = FreeFile
    Open Environ("TEMP") & "\eof_demo.txt" For Output As #f
    Print #f, "one"
    Print #f, "two"
    Close #f

    Open Environ("TEMP") & "\eof_demo.txt" For Input As #f
    Debug.Print EOF(f)          ' nothing read yet
    Line Input #f, s
    Debug.Print EOF(f)          ' one of two lines read
    Line Input #f, s
    Debug.Print EOF(f)          ' both lines read
    Close #f
End Sub
```

```
False
False
True
```

## Gotchas

- **An empty file is `EOF = True`** before any read. `Do While Not EOF(f)`
  therefore does zero iterations — it does not raise an error.
- **`EOF` is about the read position**, not about "characters left". After
  `Input #` the position skips the separators, so a two-line file gives
  `EOF = False` after reading the first value and `True` after the second.
  (Measured — see `HANDOVER.md` §5 "EOF semantics".)
- **`EOF` on `Output` is always `True`.** The file has no readable
  content from the point of view of the handle. Do not use `EOF` to detect
  whether a write finished.
- `EOF` needs an **open** file number. Using a number that was never
  opened or has been closed raises `Err 52` (`Bad file name or number`).
- **`Input #` past the end raises `Err 62`** (`Input past end of file`)
  before `EOF` can be asked again. Test `EOF` **before** reading:
  ```vba
  Do While Not EOF(f)
      Line Input #f, s
      Debug.Print s
  Loop
  ```

## See also

- [LOF](lof.md) — total size in bytes
- [Loc](loc.md) — current position
- [FileLen](filelen.md) — size of a **closed** file
