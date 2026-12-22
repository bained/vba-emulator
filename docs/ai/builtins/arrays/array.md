# Array

> `Array([arglist]) → Variant()`

Builds a **0-based** Variant array from the arguments.

| | |
|---|---|
| **Returns** | `Variant()` array, `LBound = 0`, `UBound = n - 1` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_array` |
| **Errors** | none |

## Example

```vba
Dim a
a = Array(1, 2, 3)
Debug.Print LBound(a) & ".." & UBound(a)
Debug.Print a(0)
Debug.Print a(2)
Debug.Print TypeName(a)
```

```
0..2
1
3
Variant()
```

## Gotchas

- **0-based.** `Array(1, 2, 3)` has indices **0, 1, 2**. This is
  different from `Dim a(3)` (also 0-based) and from `ReDim a(1 To 3)`
  (1-based). Always use `LBound`/`UBound` rather than assuming.
- **`Array()` with no arguments** is an empty array: `UBound` is `-1`,
  `LBound` is `0`.
- **Elements can be mixed types**: `Array(1, "two", 3.5, True, Null)` is
  legal. Each element keeps its own `TypeName`.
- Assigning `Array(...)` to a **typed** variable is allowed by the
  emulator but raises `Err 13` in Excel:
  ```vba
  Dim a() As Long
  a = Array(1, 2, 3)     ' Excel: Err 13. Emulator: succeeds (silently)
  ```
  ⚠️ **Known difference:** the emulator does not check assignment
  types. The array is stored as a Variant array regardless of the
  declared type. Works the same in both when the target is a Variant.
- To get a 1-based array, build it with `ReDim` instead. `Array` is
  always 0-based in VBA.

## See also

- [LBound](lbound.md), [UBound](ubound.md)
- [Split](../strings/split.md) — also 0-based
- [IsArray](../typecheck/isarray.md)
