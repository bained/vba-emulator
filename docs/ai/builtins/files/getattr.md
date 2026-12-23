# GetAttr

> `GetAttr(pathname) → Integer`

The file's Windows attributes, as a **sum of the `vb*` constants**.

| | |
|---|---|
| **Returns** | `Integer` — bit mask of the attributes |
| **Excel** | identical for `vbArchive` and `vbDirectory`; `vbHidden`/`vbSystem` are not reported |
| **Emulator** | `src/files.rs` — `FileTable::get_attr` |
| **Errors** | `Err 53` (`File not found`) |

## Example

```vba
Sub Main()
    Open "plain.txt" For Output As #1
    Print #1, "x"
    Close #1

    MkDir "folder"

    Debug.Print GetAttr("plain.txt")
    Debug.Print GetAttr("folder")
    Debug.Print (GetAttr("plain.txt") And vbDirectory) <> 0
    Debug.Print (GetAttr("folder") And vbDirectory) <> 0
End Sub
```

```
32
16
False
True
```

## The bits

| Constant | Value | When |
|---|---|---|
| `vbNormal` | 0 | never returned by `GetAttr` (it is the "no flags" name) |
| `vbReadOnly` | **1** | the file is read-only |
| `vbHidden` | 2 | *not reported* by the emulator |
| `vbSystem` | 4 | *not reported* by the emulator |
| `vbDirectory` | **16** | the path is a folder |
| `vbArchive` | **32** | `GetAttr` of a **file** — see below |
| `vbAlias` | 64 | Macintosh only, never |

## Gotchas

- **A file reports `vbArchive` (32), not `vbNormal` (0).** Windows marks
  every new or modified file with Archive ("changed since last backup"),
  so in practice every file has it. This is why `GetAttr(f)` is `32`, and
  Microsoft's own example says `GetAttr("MYDIR") = 16` for a folder.
- **A folder is `16`, not `16 + 32`.** There is no Archive bit on a
  directory. Do not test `If GetAttr(p) = 16` — a read-only folder could
  differ; use the bitwise form.
- **Always test bitwise**, exactly as Microsoft documents:
  ```vba
  If (GetAttr(p) And vbDirectory) <> 0 Then   ' correct
  If GetAttr(p) = vbDirectory Then            ' fragile
  ```
  ⚠️ A common mistake is `(GetAttr(p) And vbDirectory) = True`. In VBA
  `True` is `-1`, so `16 = True` is **False**. Compare to `<> 0`.
- **Combining bits:** a read-only file reports `33` (`32 Or 1`):
  ```vba
  SetAttr "plain.txt", vbReadOnly
  Debug.Print GetAttr("plain.txt")               ' 33
  Debug.Print (GetAttr("plain.txt") And vbReadOnly) <> 0   ' True
  ```
- **Missing file → `Err 53`**, not `0`:
  ```vba
  On Error Resume Next
  Debug.Print GetAttr("nope.txt")   ' 0
  Debug.Print Err.Number            ' 53
  ```

## Differences from Excel

| Case | Emulator | Excel |
|---|---|---|
| hidden file (`attrib +H`) | `32` (Hidden bit lost) | `34` |
| system file | no System bit | `36` |
| `SetAttr …, vbHidden` | no effect | sets the bit |

Only `vbReadOnly` can be **set** by the emulator — see
[`SetAttr`](#) in `_all.md`. `vbHidden`/`vbSystem` need Windows API calls
that the portable Rust filesystem does not expose.

## See also

- [Dir](dir.md) — which files exist
- [FileLen](filelen.md), [FileDateTime](filedatetime.md)
- `_all.md` — the `vb*` constants and `SetAttr`
