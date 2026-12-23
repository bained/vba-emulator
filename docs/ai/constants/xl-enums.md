# `xl*` and `ad*` constants — all 55

> 47 Excel enum values + 8 ADO cursor/lock values. Every number below was
> printed by the emulator.

## Search and lookup

| Constant | Value | Enum |
|---|---|---|
| `xlByRows` | **1** | `XlSearchOrder` |
| `xlByColumns` | **2** | `XlSearchOrder` |
| `xlNext` | **1** | `XlSearchDirection` |
| `xlPrevious` | **2** | `XlSearchDirection` |
| `xlWhole` | **1** | `XlLookAt` |
| `xlPart` | **2** | `XlLookAt` |
| `xlFormulas` | **-4123** | `XlFindLookIn` |
| `xlValues` | **-4163** | `XlFindLookIn` |
| `xlComments` | **-4144** | `XlFindLookIn` |

## Direction — where `End(xlUp)` goes

| Constant | Value |
|---|---|
| `xlUp` | **-4162** |
| `xlDown` | **-4121** |
| `xlToLeft` | **-4159** |
| `xlToRight` | **-4161** |
| `xlShiftDown` | -4121 |
| `xlShiftToRight` | -4161 |

## Sheets

| Constant | Value | Enum |
|---|---|---|
| `xlSheetHidden` | **0** | `XlSheetVisibility` |
| `xlSheetVisible` | **-1** | `XlSheetVisibility` |
| `xlSheetVeryHidden` | **2** | `XlSheetVisibility` |
| `xlSheetHiddenVisible` | **-1** | alias of `xlSheetVisible` |

## Files and formats

| Constant | Value | Enum |
|---|---|---|
| `xlOpenXMLWorkbook` | **51** | `XlFileFormat` (`.xlsx`) |
| `xlOpenXMLWorkbookMacroEnabled` | **52** | `XlFileFormat` (`.xlsm`) |
| `xlWorkbookNormal` | **-4143** | `XlFileFormat` (`.xls`) |

## Formatting

| Constant | Value |
|---|---|
| `xlThin` | 2 |
| `xlContinuous` | 1 |
| `xlNone` | **-4142** |
| `xlAutomatic` | **-4105** |

## Sort and calculation

| Constant | Value |
|---|---|
| `xlAscending` | 1 |
| `xlDescending` | 2 |
| `xlCalculationManual` | **-4135** |
| `xlCalculationAutomatic` | **-4105** |

## Charts

| Constant | Value | Enum |
|---|---|---|
| `xlCategory` | **2** | `XlAxisType` |
| `xlValue` | **1** | `XlAxisType` |
| `xlLocationAsNewSheet` | 1 | `XlChartLocation` |
| `xlLocationAsObject` | 2 | `XlChartLocation` |

## Cells and ranges

| Constant | Value | Enum |
|---|---|---|
| `xlCellTypeVisible` | **12** | `XlCellType` |
| `xlCellTypeBlank` | **4** | `XlCellType` |
| `xlCellTypeLastCell` | **11** | `XlCellType` |
| `xlCellTypeConstants` | **2** | `XlCellType` |
| `xlCellTypeFormulas` | **-4123** | `XlCellType` |
| `xlAnd` | **1** | `XlAutoFilterOperator` |
| `xlOr` | **2** | `XlAutoFilterOperator` |
| `xlEdgeLeft` | **7** | `XlBordersIndex` |
| `xlEdgeTop` | **8** | `XlBordersIndex` |
| `xlEdgeBottom` | **9** | `XlBordersIndex` |
| `xlEdgeRight` | **10** | `XlBordersIndex` |

## Text to columns

| Constant | Value |
|---|---|
| `xlDelimited` | 1 |
| `xlFixedWidth` | 2 |

<a id="ado"></a>
## ADO — cursor and lock types

| Constant | Value | Enum |
|---|---|---|
| `adOpenForwardOnly` | **0** | `CursorTypeEnum` |
| `adOpenKeyset` | **1** | `CursorTypeEnum` |
| `adOpenDynamic` | **2** | `CursorTypeEnum` |
| `adOpenStatic` | **3** | `CursorTypeEnum` |
| `adLockReadOnly` | **1** | `LockTypeEnum` |
| `adLockPessimistic` | **2** | `LockTypeEnum` |
| `adLockOptimistic` | **3** | `LockTypeEnum` |
| `adLockBatchOptimistic` | **4** | `LockTypeEnum` |

⚠️ **There is no ADO engine here.** These are just numbers, so that
`Set rs = db.OpenRecordset(sql, adOpenStatic, adLockReadOnly)` **parses
and runs without `Dim`** — the call itself is a stub. See `06-objects.md`.

## The traps

```
xlUp = -4162          NEGATIVE — an enum value, not a row offset
xlSheetVisible = -1   the same number as True
xlCellTypeFormulas = -4123 = xlFormulas   two enums, one value
xlAnd = 1, xlOr = 2   the reverse of most people's guess
xlValue = 1           (was "xlavalue" — a silent typo, bug 55)
xlNone = -4142        not 0!   0 is a valid border weight, not "none"
```

- **`xlNone` is `-4142`, not `0`.** `Borders(xlEdgeBottom).LineStyle =
  xlNone` clears the line; `= 0` would mean `xlLineStyleNone`'s neighbour
  and is not the same thing.
- **`xlAutomatic` and `xlCalculationAutomatic` are both `-4105`** — two
  different enums sharing a value. Harmless, but do not use the result to
  tell them apart.
- **`xlFormulas` and `xlCellTypeFormulas` are both `-4123`.** Same story.

## What is NOT here

These are used by real macros but **absent** — they evaluate to `Empty`
(see `_all.md`):

| Missing group | Examples |
|---|---|
| `XlHAlign` / `XlVAlign` | `xlCenter`, `xlLeft`, `xlRight`, `xlTop`, `xlBottom` |
| `XlConsolidationFunction` | `xlAverage`, `xlCount`, `xlSum`, `xlMin`, `xlMax`, `xlStDev` |
| `XlNumberFormat` | `xlGeneralFormat`, `xlTextFormat` |
| `XlPageOrientation` | `xlPortrait`, `xlLandscape` |
| `XlReferenceStyle` | `xlA1`, `xlR1C1` |
| `XlPattern` | `xlSolid`, `xlDot` |
| `XlComparison` | `xlEqual`, `xlNotEqual`, `xlGreater`, `xlLess` |
| `XlLegendPosition` | `xlLegend`, `xlNothing` |
| `XlLineStyle` (other) | `xlDash`, `xlDashDot`, `xlDouble` |
| `XlWindowState` | `xlMaximized`, `xlMinimized`, `xlNormal` |
| `XlPasteType` | `xlPasteValues`, `xlPasteFormats`, `xlPasteAll` |
| `XlYesNoGuess` | `xlYes`, `xlNo`, `xlGuess` |
| **`RGB()`** | not a constant — a *function*, and it is **not implemented** (`Err 35`) |

**The emulator does not have the Excel object model**, so most `xl*`
groups have nothing to pass their values to. The 47 here are the ones the
test corpus actually used.

## See also

- [vb-enums.md](vb-enums.md), [vb-msgbox.md](vb-msgbox.md),
  [vb-files.md](vb-files.md), [vb-color.md](vb-color.md),
  [vb-date.md](vb-date.md)
- [_all.md](_all.md) — how constants behave; the `Empty` trap
- `limits.md` — why there is no `Range`, `Cells`, `Worksheet`
- `_FIXED.md` — bug 55 (`xlValue` typo)
