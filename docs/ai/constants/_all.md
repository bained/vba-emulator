# Constants — all 127

Every constant below was **executed** against the binary (see
`tests/doc_bugs.rs`, `bug55_*`). Values marked ✅ were also checked
against Microsoft's documentation.

| Group | Count | File |
|---|---|---|
| `vb*` — strings, Err, VarType, MsgBox, weekdays, attributes, colours, compare | **72** | [vb-enums.md](vb-enums.md), [vb-color.md](vb-color.md), [vb-msgbox.md](vb-msgbox.md), [vb-files.md](vb-files.md), [vb-date.md](vb-date.md) |
| `xl*` — Excel enums | **47** | [xl-enums.md](xl-enums.md) |
| `ad*` — ADO cursor/lock | **8** | [xl-enums.md](xl-enums.md#ado) |

## How a constant behaves

```vba
Debug.Print vbYesNo        ' 4
Debug.Print TypeName(vbYesNo)   ' Long
Debug.Print VarType(vbYesNo)    ' 3 (vbLong)
Debug.Print xlUp + 100          ' -4062 — ordinary arithmetic
Debug.Print xlUp = xlup         ' True — names are case-insensitive
```

- **Always `Long`**, never `Variant` or `Integer`.
- **Case-insensitive** — `xlup`, `xlUp`, `XLUP` are the same name.
- **Usable in any expression** — `+`, `And`, `Or`, passing to a function.
- **Not assignable** — `vbYesNo = 5` is a compile error in Excel
  (constants are `Const`).
- **No `Long` suffix needed** — `xlUp&` is unnecessary.

## The traps

```
xlUp          = -4162   NEGATIVE (it is an XlDirection enum, not a row offset)
xlSheetVisible= -1      same value as True
xlCellTypeFormulas = -4123   same as xlFormulas (two enums, one number)
xlAnd = 1, xlOr = 2     reversed from what most people guess
vbGreen = 65280 = &H00FF00  BGR order, NOT &H008000
vbRed   = 255   = &H0000FF
vbYesNo = 4 (style)     vbYes = 6 (result) — different numbers!
vbOK    = 1 (result)    vbOKOnly = 0 (style)
vbUseSystem = 0         same as vbSunday/vbUseSystemDayOfWeek
vbNormal = 0            the "no flags" name; GetAttr never returns it
vbArray = 8192          a bit added to a VarType, not a type by itself
```

## What is NOT here

The emulator ships **127** constants — enough for the macros it was built
for, not the whole of Excel's object model. These are **absent** and will
print nothing (`Empty`) rather than erroring:

| Missing | Belongs to |
|---|---|
| `xlLegend`, `xlNothing` | `XlLegendPosition`, chart constants |
| `xlAverage`, `xlCount`, `xlSum`, `xlMin`, `xlMax`, `xlStDev` | `XlConsolidationFunction` |
| `xlVisible`, `xlHide`, `xlVeryHidden` | `XlSheetVisibility` under its **other** spellings |
| `xlGeneralFormat`, `xlTextFormat` | `XlNumberFormat` |
| `xlCenter`, `xlLeft`, `xlRight`, `xlTop`, `xlBottom` | `XlHAlign` / `XlVAlign` |
| `xlPortrait`, `xlLandscape` | `XlPageOrientation` |
| `xlA1`, `xlR1C1` | `XlReferenceStyle` |
| `xlSolid`, `xlDot` | `XlPattern` |
| `xlEqual`, `xlNotEqual`, `xlGreater`, `xlLess` | `XlComparison` (AutoFilter) |

⚠️ **An unknown constant is `Empty`, not an error.** Measured:

```vba
On Error Resume Next
Debug.Print IsEmpty(xlLegend)   ' True
Debug.Print Err.Number          ' 0  ← no error at all
Debug.Print TypeName(xlLegend)  ' Empty
```

No compile error, no runtime error — a typo silently becomes `Empty`,
which then converts to `0` in arithmetic and `""` in concatenation. That
is how `xlavalue` hid for so long.

**`--lint` catches it, but only with `Option Explicit`:**

| File | `--lint` result |
|---|---|
| `Option Explicit` + `x = xlLegend` | **`ERROR L2: undeclared variable xlLegend`** |
| no `Option Explicit` + `x = xlLegend` | `OK: no issues found` |

So the one habit that makes a typo visible is putting `Option Explicit`
at the top of every module.

### `xlValue` was a typo (fixed)

The table had `"xlavalue"` (an extra `a`), so `xlValue` evaluated to
`Empty` while `xlCategory` next to it worked. Found by printing every
constant; fixed in `_FIXED.md` bug 55. This is exactly the failure mode
described above — **a typo is silent**.

## See also

- [vb-enums.md](vb-enums.md) — VarType, MsgBox, compare, Err
- [vb-date.md](vb-date.md) — `vbSunday` … `vbSaturday`
- [vb-files.md](vb-files.md) — file attributes for `GetAttr`/`SetAttr`
- [vb-color.md](vb-color.md) — BGR colours
- [vb-msgbox.md](vb-msgbox.md) — styles vs results
- [xl-enums.md](xl-enums.md) — all 47 `xl*` + 8 `ad*` + the missing ones
- `_FIXED.md` — bug 55
