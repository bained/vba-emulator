# `vb*` file attribute constants

> For `GetAttr` and `SetAttr`. Bit flags — combine with `Or`.

| Constant | Value | Bit | Meaning |
|---|---|---|---|
| `vbNormal` | **0** | — | no flags set |
| `vbReadOnly` | **1** | `0x01` | read-only |
| `vbHidden` | 2 | `0x02` | hidden |
| `vbSystem` | 4 | `0x04` | system file |
| `vbVolume` | 8 | `0x08` | volume label |
| `vbDirectory` | **16** | `0x10` | a folder |
| `vbArchive` | **32** | `0x20` | changed since last backup |
| `vbAlias` | 64 | `0x40` | Macintosh alias |

## Example

```vba
Sub Main()
    Open "a.txt" For Output As #1
    Print #1, "x"
    Close #1
    MkDir "folder"

    Debug.Print GetAttr("a.txt")
    Debug.Print GetAttr("folder")
    Debug.Print (GetAttr("a.txt") And vbDirectory) <> 0
    Debug.Print (GetAttr("folder") And vbDirectory) <> 0
    Debug.Print vbReadOnly Or vbArchive
End Sub
```

```
32
16
False
True
33
```

## Gotchas

- ⚠️ **A plain file reports `vbArchive` (32), not `vbNormal` (0).**
  Windows marks every new or changed file with Archive, and `GetAttr`
  reports it. `GetAttr(f) = vbNormal` is therefore **never true** for a
  real file. Test individual bits instead:
  ```vba
  If (GetAttr(p) And vbReadOnly) <> 0 Then ...
  ```
- ⚠️ **Compare with `<> 0`, not `= True`.** `GetAttr(p) And vbDirectory`
  gives `16`; `16 = True` is **False** because `True` is `-1`. Use
  `<> 0` or `> 0`.
- **A folder is `16`, never `16 + 32`.** There is no Archive bit on a
  directory, so `vbDirectory Or vbArchive` (48) is not a real result.
- **`vbNormal` is `0`** — it is the *absence* of flags. It is the default
  for `SetAttr`, so `SetAttr p, vbNormal` clears everything the emulator
  can clear.
- **`vbHidden` and `vbSystem` are never reported by the emulator.**
  `std::fs` does not expose them portably. `SetAttr p, vbHidden` silently
  does nothing.
- **`vbReadOnly` really works** — the one bit the emulator can set:
  ```vba
  SetAttr "a.txt", vbReadOnly
  Debug.Print GetAttr("a.txt")                        ' 33
  Debug.Print (GetAttr("a.txt") And vbReadOnly) <> 0  ' True
  SetAttr "a.txt", vbNormal
  Debug.Print GetAttr("a.txt")                        ' 32
  ```
- **`vbVolume` (8) and `vbAlias` (64) are Windows/Mac-only** — `vbAlias`
  is Macintosh, `vbVolume` is a drive label; neither is meaningful here.
- **Missing file → `Err 53`** from `GetAttr`, not `0`.
- **These constants were missing until 1.0.1** — `GetAttr(f) = vbArchive`
  could not even be written. See `_FIXED.md` bug 36.

## Differences from Excel

| Case | Emulator | Excel |
|---|---|---|
| hidden file | reports `32` | `34` (Archive + Hidden) |
| system file | no System bit | `36` |
| `SetAttr …, vbHidden` | no effect | sets the bit |
| `SetAttr …, vbSystem` | no effect | sets the bit |

## See also

- `files/getattr.md` — the function side, with the full attribute table
- `files/dir.md` — `Dir(p, vbDirectory)` is **not** supported
- [vb-enums.md](vb-enums.md) — the other `vb*` codes
- `05-lint.md` — no rule covers attributes
