# CSV — read, parse, total

> Write a CSV with `Print #`, read it back with `Line Input #` + `Split`,
> sum a column. This is the shape of most "process my files" macros.

```vba
Option Explicit

Sub Main()
    Dim path As String
    path = Environ("TEMP") & "\sales.csv"      ' the sandbox

    ' 1. Write a small CSV (Print # always appends CRLF).
    Dim f As Integer
    f = FreeFile
    Open path For Output As #f
    Print #f, "region,units,price"
    Print #f, "North,10,2.5"
    Print #f, "South,4,3.25"
    Print #f, "East,7,1.75"
    Close #f

    ' 2. Read it back line by line.
    Dim total As Double, rows As Long
    Dim line As String, cols As Variant

    f = FreeFile
    Open path For Input As #f
    Line Input #f, line                     ' the header
    Do While Not EOF(f)
        Line Input #f, line
        cols = Split(line, ",")
        total = total + CDbl(cols(1)) * CDbl(cols(2))
        rows = rows + 1
    Loop
    Close #f

    Debug.Print "rows = " & rows
    Debug.Print "total = " & Format(total, "0.00")

    ' 3. A missing file is Err 53, not a silent zero.
    On Error Resume Next
    Err.Clear
    Open Environ("TEMP") & "\nope.csv" For Input As #f
    Debug.Print "missing err = " & Err.Number
End Sub
```

```
rows = 3
total = 50.25
missing err = 53
```

## The loop that every CSV macro uses

```vba
Open path For Input As #f
Do While Not EOF(f)          ' test BEFORE reading
    Line Input #f, line
    cols = Split(line, ",")
    ' ...
Loop
Close #f
```

**Test `EOF` before reading, not after.** `Line Input #` at end-of-file
returns `""`, so the "after" form silently processes one extra empty
line — the classic off-by-one that adds a phantom `0` row.

## Gotchas

- **`Print #` always appends CRLF.** Five characters become a 7-byte
  line, so `FileLen` is not the sum of the text lengths. See
  `builtins/files/filelen.md`.
- **`Print #f, a, b` is a COMPILE ERROR in Excel** — a comma between
  arguments is only valid for `Debug.Print`. Use `;`. The emulator lints
  this as **L9**, and `Print #f` with no arguments is **L10**.
- **`Print #f, a; b` glues** with no separator. There is no automatic
  comma.
- **`Write #f, a; b` writes `"a","b"`** — quoted, comma-separated, and
  `True` becomes `#TRUE#`. It is the mirror of `Input #`, not of
  `Line Input #`.
- **`Split` on `",,"` keeps the empty field**: `Split("a,,c", ",")` has
  **three** elements, the middle one `""`. Do not assume non-empty.
- **`CDbl("1,5")` works** (comma decimal) and so does `CDbl("1.5")`; see
  `value.rs::parse_local_number`. But `CDbl("10,5")` on a thousands
  separator is ambiguous — documented limitation.
- **`FreeFile`** returns the lowest unused number. Reuse it after
  `Close`; never hard-code `#1` in two procedures.
- **The sandbox.** `Environ("TEMP")` is redirected to
  `%TEMP%\vba_sandbox`, so paths built from it always resolve inside the
  sandbox. With `--sandbox off` you get the real `%TEMP%`.
- **`Err 53`** for a missing input file, **`Err 76`** for a missing
  *path* (`FileLen`, `GetAttr` uses 53).

## `Input #` is different

`Input #` reads a **stream of values**, and CRLF is just another
separator — so `Input #f, a, b, c` crosses line boundaries:

```vba
' file:  "a1","b1"  /  "a2","b2"
Input #f, x, y, z      ' x=a1, y=b1, z=a2   ← took a2 from the NEXT line
```

It also **trims**, keeps empty fields, and types values (`42`→Long,
`3.5`→Double, `#TRUE#`→Boolean). Past the end it raises **Err 62**, not
`""`. See `builtins/files/_all.md`.

## Writing CSV that Excel can open

```vba
Print #f, "name,amount"           ' header, no quotes needed
Print #f, name & "," & amount     ' numbers unquoted
```

Excel splits on the **locale** list separator, so a file written with
`;` on a comma-locale machine opens in one column. Write `,` and let the
import dialog handle it, or write with `Write #` (always comma).

## See also

- [hello.md](hello.md) — before files, after `Debug.Print`
- [text-transform.md](text-transform.md) — cleaning the fields you split
- `builtins/files/_all.md` — `Open`/`Print #`/`Input #` semantics
- `03-sandbox.md` — what the sandbox hides
