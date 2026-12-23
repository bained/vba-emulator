# Loc

> `Loc(filenumber) → Long`

The current read/write position of an **open** file.

| | |
|---|---|
| **Returns** | `Long` — position, **meaning depends on the open mode** |
| **Excel** | identical for Binary; sequential is `pos \ 128` |
| **Emulator** | `src/files.rs` — `FileTable::loc` |
| **Errors** | `Err 52` for a number that is not open |

## The value depends on the mode

Microsoft's `Loc` page gives three different answers:

| Open mode | `Loc` returns |
|---|---|
| **Sequential** (`Input`, `Output`, `Append`) | current byte position **÷ 128** |
| **Binary** | position of the next byte, **1-based** |
| **Random** | number of the last record read/written |

## Example

```vba
Sub Main()
    Open "s.txt" For Output As #1
    Print #1, "12345"
    Close #1

    ' Sequential
    Open "s.txt" For Input As #1
    Debug.Print Loc(1)
    Dim s As String
    Line Input #1, s
    Debug.Print Loc(1)
    Close #1

    ' Binary
    Open "s.txt" For Binary As #1
    Debug.Print Loc(1)
    Dim b As Byte
    Get #1, , b
    Debug.Print Loc(1)
    Close #1
End Sub
```

```
0
0
1
2
```

The file is 7 bytes. In Sequential mode `7 \ 128` is **0** — the whole
file fits in one 128-byte block. In Binary mode `Loc` starts at 1 and
moves to 2 after reading one byte.

## `Seek` and `Loc` share one coordinate system

```vba
Open "s.dat" For Binary As #1
Seek #1, 3
Debug.Print Loc(1)     ' 3 — the next byte to read is #3
Dim b As Byte
Get #1, , b            ' reads byte 3
Debug.Print Loc(1)     ' 4
Close #1
```

Microsoft's `Seek` page says the position is 1 – 2,147,483,647 and
applies to the **next** read/write. `Loc` reports the same number, so
`Seek #n, k` followed by `Loc(n)` gives back `k`.


## Gotchas

- **Sequential `Loc` is nearly useless, and that is by design.**
  Microsoft says so: *"information returned by Loc for sequential files
  is neither used nor required."* Anything under 128 bytes gives 0.
  Do not use it to track a read position in a text file.
- **`Loc` for Binary is 1-based and points at the NEXT byte**, in the
  same coordinate system as `Seek #n, pos` (documented under the `Seek`
  statement as "the position for the **next** read/write operation,
  1 – 2,147,483,647"). So:
  ```vba
  Seek #1, 3
  Debug.Print Loc(1)     ' 3
  Get #1, , b            ' reads byte 3
  Debug.Print Loc(1)     ' 4
  ```
- **`Byte` is 1 byte.** `Get #1, , b` with `Dim b As Byte` advances the
  position by **1**, not 2 — measured in Excel (`Len(b)` is 1). The
  emulator had this wrong (it treated `Byte` as `Integer`) until it was
  caught by the `Loc` tests.
- **`Get #n, pos` overrides `Seek`.** A record number in `Get`/`Put`
  wins over the position set by `Seek` — Microsoft documents this on the
  `Seek` page.
- **`Loc` on a number that is not open → `Err 52`.**
- `Loc` never raises `Err 62`; it is safe to call at end-of-file.

## Not implemented

- **`Seek(n)` as a FUNCTION does not exist** — there is no `x = Seek(n)`
  in VBA either. `Seek` is a **statement**: `Seek #n, pos`. The emulator
  parses the statement and stores the position; `Loc` reports it.
- **`Input(n, #f)`** (Microsoft's `Loc` example uses it to read one
  character at a time) is **not implemented**. Use `Get #n, , b` with a
  `Byte`.

## See also

- [LOF](lof.md) — total size
- [EOF](eof.md) — have we reached the end?
- [FreeFile](freefile.md) — where the number comes from
