# File functions — all of them

> 8 functions + 2 statements. **`Seek` and `Input(n, #f)` are NOT
> functions** — see "What does not exist" below.

| Function | Signature | Short |
|---|---|---|
| [Dir](dir.md) | `Dir[(pathname)]` | iterate file names by wildcard |
| [EOF](eof.md) | `EOF(n)` | read position at end of file? |
| [FileDateTime](filedatetime.md) | `FileDateTime(path)` | last modified, as a `Date` |
| [FileLen](filelen.md) | `FileLen(path)` | size of a **closed** file, bytes |
| [FreeFile](freefile.md) | `FreeFile[(range)]` | next free file number |
| [GetAttr](getattr.md) | `GetAttr(path)` | Windows attributes (`vb*` bits) |
| [Loc](loc.md) | `Loc(n)` | current position of an open file |
| [LOF](lof.md) | `LOF(n)` | size of an **open** file, bytes |

### Statements in the same group (not functions)

| Statement | Meaning |
|---|---|
| `Open path For mode As #n` | `Input`, `Output`, `Append`, `Binary`, `Random` |
| `Close [#n]` | close one, or all when the number is omitted |
| `Print #n, …` / `Write #n, …` | text output |
| `Line Input #n, s` / `Input #n, …` | text input |
| `Get #n, [pos], v` / `Put #n, [pos], v` | binary I/O |
| `Seek #n, pos` | set the position for the next read/write |
| `Kill`, `FileCopy`, `MkDir`, `RmDir` | filesystem changes |
| `SetAttr path, attrs` | set attributes (only `vbReadOnly`) |
| `ChDir`, `CurDir` | working directory (no-op under the sandbox) |

## `FileLen` vs `LOF` — the pair everyone confuses

| | `FileLen(path)` | `LOF(n)` |
|---|---|---|
| Argument | a **path** | a **file number** |
| File may be closed | **yes** | no |
| File is open | returns the size **before** opening | returns the **live** size |

Microsoft's rule: *"Use the FileLen function to obtain the length of a
file that is not open"* and *"To obtain the length of an open file, use
the LOF function."*

```vba
' First make a 7-byte file: "12345" + CRLF
Open "data.txt" For Output As #1
Print #1, "12345"
Close #1
Debug.Print FileLen("data.txt")   ' 7

' Reopen for Output — the file is truncated on disk at once
Open "data.txt" For Output As #1
Print #1, "AB"
Debug.Print FileLen("data.txt")   ' 7 — the OLD size, not 0 and not 4
Debug.Print LOF(1)                ' 4 — "AB" + CRLF, live
Close #1
Debug.Print FileLen("data.txt")   ' 4
```

## The traps, in one place

```
Print # always adds CRLF            "12345" -> FileLen 7, not 5
FileLen on an OPEN file             returns the size BEFORE opening
GetAttr(file) = 32                  vbArchive — NOT 0 (vbNormal)
GetAttr(folder) = 16                vbDirectory, no Archive bit
(GetAttr(p) And vbDirectory) = True WRONG — True is -1; use <> 0
Loc in Sequential mode              7 bytes -> 0 (7 \ 128)
Loc in Binary mode                  1-based, points at the NEXT byte
Seek #n, pos                        a STATEMENT — `x = Seek(n)` is not VBA
Input(n, #f)                        NOT implemented — use Get # with Byte
Dir("*.txt") then Dir               the second call continues the search
Dir is case-insensitive             "*.TXT" finds "a.txt"
Byte in Get #                       1 byte — not 2
EOF for an Output file              always True
FileLen("nope")                     Err 76, not 0
GetAttr / FileDateTime("nope")      Err 53
LOF / Loc / EOF(unopened number)    Err 52
```

## Common idioms

```vba
' Read a text file line by line
Dim f As Integer, s As String
f = FreeFile
Open path For Input As #f
Do While Not EOF(f)
    Line Input #f, s
    Debug.Print s
Loop
Close #f

' Write a text file
Dim f2 As Integer
f2 = FreeFile
Open path For Output As #f2      ' truncates the file at once
Print #f2, "header"
Print #f2, "value="; 42          ' no space between the two parts
Close #f2

' List a folder
Dim name As String
name = Dir(folder & "\*.txt")
Do While name <> ""
    Debug.Print name             ' the NAME only, no path
    name = Dir
Loop

' Does the file exist?
If Dir(path) <> "" Then Debug.Print "exists"

' Is it a folder?
If (GetAttr(path) And vbDirectory) <> 0 Then Debug.Print "folder"

' Binary read of one byte at a time
Dim b As Byte
Open path For Binary As #1
Do While Loc(1) <= LOF(1)
    Get #1, , b
    Debug.Print b;
Loop
Close #1
```

## What does NOT exist

⚠️ Two names look like they should be here and are **not**:

| Name | Status |
|---|---|
| **`Seek(n)` as a function** | **No.** `Seek` is a **statement** (`Seek #n, pos`) and a lexer keyword. `x = Seek(1)` is a parse error — in Excel too. Use it as a statement; read the position back with `Loc(n)`. |
| **`Input(n, #f)`** | **Not implemented.** Microsoft's `Loc` example reads characters with `Input(1, #1)`; the emulator has no such function. Use `Get #n, , b` with `Dim b As Byte` instead. |
| `InputBox`, `MsgBox` in this group | not file functions — see `misc/` |
| `EOF` on a directory handle | directories cannot be opened |

So the files group is **8 functions** (the table at the top) plus the
statements above — not 9, not 10.

## Differences from Excel

| Feature | Emulator | Excel |
|---|---|---|
| `vbHidden` / `vbSystem` in `GetAttr` | never reported | reported |
| `SetAttr … vbHidden` | no effect | sets the bit |
| `Dir(path, vbDirectory)` | `attributes` ignored — files only | includes folders |
| `Dir("sub")` for a folder | `""` | `"sub"` |
| `FreeFile(1)` (256–511 range) | returns from `1..511` | 256–511 |
| `Loc` for `Random` | byte position | record number |
| Sandbox | only `%TEMP%\vba_sandbox` unless `--sandbox off` | full filesystem |

## Fixed in 1.0.1 (files group)

- `GetAttr` of a file: `0` → **`32`** (`vbArchive`); a read-only file →
  `33`; a folder stays `16`.
- `GetAttr` of a missing file: silent `0` → **`Err 53`**.
- `Dir` was a stub (returned the literal name if the path existed, `""`
  otherwise) → **real iteration**: `*`/`?`, case-insensitive, sorted,
  new-search vs continue, `""` at the end.
- `Dir` on an empty folder panicked (`removal index (is 0) should be <
  len`) → returns `""`.
- `SetAttr` was a silent no-op → **`vbReadOnly` really works**.
- `Loc` in Sequential mode: raw byte position → **`pos \ 128`**.
- `Loc` in Binary mode: `pos + 1` (same coordinates as `Seek`).
- `FileLen` of an **open** file: `0` → **the size before opening**.
- `Byte` in `Get #`/`Put #`: 2 bytes → **1 byte**.
- `:` after a **call** (`Err.Clear: …`, `Debug.Print "x": …`,
  `obj.Method …: …`) → **works**; previously a parse error. The
  assignment form `a = 1: b = 2` already worked.
- `Hello: Hello` (two sub calls on one line) → both run; previously the
  second was silently swallowed as an argument of the first.

## See also

- `03-sandbox.md` — what the sandbox hides
- `05-lint.md` — L9 (`Print #` with a comma), L10 (`Print #` without
  arguments)
- `examples/csv-processing.md` — a full read/parse/write example
