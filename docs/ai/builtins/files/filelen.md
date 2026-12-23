# FileLen

> `FileLen(pathname) → Long`

Size of a file in **bytes**.

| | |
|---|---|
| **Returns** | `Long` — bytes |
| **Excel** | identical |
| **Emulator** | `src/files.rs` — `FileTable::file_len` |
| **Errors** | `Err 76` when the file (or its folder) does not exist |

## Example

```vba
Sub Main()
    Dim f As Integer
    f = FreeFile
    Open "data.txt" For Output As #f
    Print #f, "12345"
    Close #f
    Debug.Print FileLen("data.txt")
End Sub
```

```
7
```

**7, not 5:** `Print #` always appends `CRLF` (2 bytes). `"12345"` is 5
characters, the file is 7 bytes. This matches Excel byte for byte
(measured — `ProbeFileLen.bas`).

## Gotchas

- **`Print #` adds CRLF.** Every `Print #f, "x"` costs `Len("x") + 2`.
  A file written with three `Print #` lines is 6 bytes longer than the
  sum of its text.
- **`FileLen` on an OPEN file returns the size BEFORE opening**, not
  the current size — Microsoft's documentation says exactly that:

  > *"If the specified file is open when the FileLen function is
  > called, the value returned represents the size of the file
  > immediately before it was opened."*

  ```vba
  Open "data.txt" For Output As #1
  Print #1, "12345"
  Close #1

  Open "data.txt" For Output As #1    ' truncated on disk at once
  Print #1, "AB"
  Debug.Print FileLen("data.txt")     ' 7  — the OLD size
  Debug.Print LOF(1)                  ' 4  — the live size
  Close #1
  Debug.Print FileLen("data.txt")     ' 4  — after Close
  ```
  This was the "FileLen mystery" written up in `HANDOVER.md` §3. It was
  never a bug — the first probe simply measured while the file was open.
- **Use `LOF` for an open file.** That is what Microsoft recommends.
- **A missing file raises `Err 76`**, it does **not** return `0`:
  ```vba
  On Error Resume Next
  Debug.Print FileLen("C:\no_such_path\no.txt")   ' 0
  Debug.Print Err.Number                          ' 76
  ```
  Returning `0` silently (the old behaviour) was a _silent bug_: code
  with `On Error` could not tell "empty" from "missing".
- **`FileLen` ≠ `Len`.** `Len` counts characters in a string; `FileLen`
  counts bytes on disk. A UTF-8 file of 5 Cyrillic letters is 10 bytes.
- Under the default sandbox only `%TEMP%\vba_sandbox` is visible; an
  absolute path outside it raises `Err 52`.

## See also

- [LOF](lof.md) — size of an **open** file
- [Dir](dir.md) — does the file exist at all?
- [FileDateTime](filedatetime.md) — when was it last written
