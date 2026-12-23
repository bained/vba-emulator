# LOF

> `LOF(filenumber) → Long`

Size in **bytes** of an **open** file.

| | |
|---|---|
| **Returns** | `Long` — bytes |
| **Excel** | identical |
| **Emulator** | `src/files.rs` — `FileTable::lof` |
| **Errors** | `Err 52` for a number that is not open |

## Example

```vba
Sub Main()
    Dim f As Integer
    f = FreeFile
    Open "size.txt" For Output As #f
    Print #f, "abcdef"
    Close #f

    Open "size.txt" For Input As #f
    Debug.Print LOF(f)
    Dim s As String
    Line Input #f, s
    Debug.Print LOF(f)
    Debug.Print Len(s)
    Close #f
End Sub
```

```
8
8
6
```

`"abcdef"` is 6 characters, the file is 8 bytes (`Print #` adds CRLF),
and **`LOF` does not change as you read** — it is the size, not the
position.

## Gotchas

- **`LOF` vs `FileLen`:**

  | | `LOF(n)` | `FileLen(path)` |
  |---|---|---|
  | Needs the file **open** | yes | no |
  | Argument | file number | path |
  | For an open file | **live size** | size **before** opening |

  Microsoft: *"Use the FileLen function to obtain the length of a file
  that is not open."* And in `FileLen`: *"To obtain the length of an
  open file, use the LOF function."*
- **`LOF` is a snapshot of the buffer size**, not the position. Reading
  does not move it; only writing (which can grow the buffer) does.
- **At the "end" of a text file there is still CRLF.** `LOF` is 8 for a
  one-line file of 6 characters. To count *characters*, count what you
  read, not `LOF`.
- **`LOF` for a file opened for `Output` is 0 until something is
  written**, then grows with each `Print #` — but the number is only
  written through on `Close`/`Flush`.
- **`LOF(0)` or a number that is not open → `Err 52`** (`Bad file name or
  number`). Use `FreeFile` and keep the number.
- The classic read-to-end loop uses `LOF` with `Seek`/`Input` in Binary
  mode — see the Microsoft `Loc` example. `Input(n, #f)` itself is **not
  implemented**; use `Get #` instead.

## See also

- [FileLen](filelen.md) — size of a **closed** file
- [EOF](eof.md), [Loc](loc.md)
- [FreeFile](freefile.md) — where the number comes from
