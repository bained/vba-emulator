# FileDateTime

> `FileDateTime(pathname) → Date`

When the file was **created or last modified**, as a `Date`.

| | |
|---|---|
| **Returns** | `Date` (OML serial number) |
| **Excel** | identical |
| **Emulator** | `src/files.rs` — `FileTable::file_datetime` |
| **Errors** | `Err 53` (`File not found`) |

## Example

```vba
Sub Main()
    Dim f As Integer
    f = FreeFile
    Open "stamp.txt" For Output As #f
    Print #f, "x"
    Close #f

    Dim d
    d = FileDateTime("stamp.txt")
    Debug.Print TypeName(d)
    Debug.Print IsDate(d)
    Debug.Print Year(d) >= 2024
End Sub
```

```
Date
True
True
```

The exact value depends on when the file was written, so the example
only checks the **type** and the year. In Excel `Debug.Print d` shows
the date in your locale (`2/12/93 4:35:47 PM`); here the serial is what
counts, and `Year`, `Month`, `Day`, `Hour`, `DateDiff` all work on it.

## Gotchas

- **It is a real `Date`, not a string.** `TypeName` is `Date`, `IsDate`
  is `True`, and arithmetic works: `d - Now()` gives days.
- **`Int(d)` is the date at midnight**, `.5` is noon:
  ```vba
  If Int(FileDateTime(p)) = Date Then Debug.Print "changed today"
  ```
- **Modification time, not creation time.** The emulator uses the
  filesystem's `modified` timestamp. On Windows that is
  "last written", which is what Excel's FileDateTime reports for a file
  that has been edited.
- **Missing file → `Err 53`**, not a silent zero:
  ```vba
  On Error Resume Next
  Debug.Print FileDateTime("nope.txt")   ' Empty
  Debug.Print Err.Number                 ' 53
  ```
- **Serial epoch.** The value is an OLE Automation serial — days since
  `1899-12-30`. For a modern file it looks like `45678.5`. The emulator
  and Excel agree from 1900-03-01 onward; see `dates/_all.md` for the
  Lotus 1-2-3 leap-year note.
- Under the default sandbox only `%TEMP%\vba_sandbox` is visible.

## See also

- [FileLen](filelen.md), [Dir](dir.md), [GetAttr](getattr.md)
- [Date / Now / Timer](../dates/now.md) — the current clock
- [DateDiff](../dates/datediff.md) — "changed how long ago?"
