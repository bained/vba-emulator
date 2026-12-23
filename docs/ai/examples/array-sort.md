# Array sort — by column, returning a new array

> Sort a 2D array by the n-th column. Returns a **new** array so the
> caller keeps the original — the working alternative to `ByRef`
> whole-array assignment, which the emulator does not support.

```vba
Option Explicit

' Returns a NEW array sorted by `col` (1-based). The input is untouched.
Function SortByColumn(ByVal arr As Variant, ByVal col As Long) As Variant
    Dim lb As Long, ub As Long
    Dim tmp As Variant
    Dim i As Long, j As Long

    lb = LBound(arr, 1)
    ub = UBound(arr, 1)
    ReDim tmp(lb To ub, LBound(arr, 2) To UBound(arr, 2))
    For i = lb To ub
        For j = LBound(arr, 2) To UBound(arr, 2)
            tmp(i, j) = arr(i, j)
        Next j
    Next i

    Call QuickSortRows(tmp, col, lb, ub)
    SortByColumn = tmp
End Function

Private Sub QuickSortRows(ByRef a As Variant, ByVal col As Long, _
                          ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, k As Long
    Dim pivot As Variant, tmpRow As Variant

    If lo >= hi Then Exit Sub

    i = lo
    j = hi
    pivot = a((lo + hi) \ 2, col)       ' integer division

    Do
        Do While a(i, col) < pivot
            i = i + 1
        Loop
        Do While a(j, col) > pivot
            j = j - 1
        Loop
        If i <= j Then
            ' Swap the WHOLE rows i and j (all columns).
            ReDim tmpRow(LBound(a, 2) To UBound(a, 2))
            For k = LBound(a, 2) To UBound(a, 2)
                tmpRow(k) = a(i, k)
            Next k
            For k = LBound(a, 2) To UBound(a, 2)
                a(i, k) = a(j, k)
            Next k
            For k = LBound(a, 2) To UBound(a, 2)
                a(j, k) = tmpRow(k)
            Next k
            i = i + 1
            j = j - 1
        End If
    Loop Until i > j

    If lo < j Then Call QuickSortRows(a, col, lo, j)
    If i < hi Then Call QuickSortRows(a, col, i, hi)
End Sub

Sub Main()
    Dim a As Variant, i As Long
    ReDim a(1 To 4, 1 To 2)
    a(1, 1) = "Charlie" : a(1, 2) = 30
    a(2, 1) = "Alice"   : a(2, 2) = 25
    a(3, 1) = "Eve"     : a(3, 2) = 35
    a(4, 1) = "Bob"     : a(4, 2) = 22

    Dim byAge As Variant
    byAge = SortByColumn(a, 2)
    For i = 1 To 4
        Debug.Print byAge(i, 1) & "=" & byAge(i, 2)
    Next i

    Debug.Print "orig = " & a(1, 1) & "," & a(2, 1)
End Sub
```

```
Bob=22
Alice=25
Charlie=30
Eve=35
orig = Charlie,Alice
```

The last line is the point: **the original is unchanged**.

## Why it returns a new array

The natural VBA version mutates in place:

```vba
Sub SortArr(ByRef arr As Variant)
    arr = tmpArr        ' the caller sees the new array (Excel semantics)
End Sub
```

✅ **`ByRef` works in both directions** — since v1.0.2:

| Form | Caller sees it |
|---|---|
| `arr(2) = 99` (element) | ✅ always worked (shared `Rc`) |
| `arr = tmpArr` (whole variable) | ✅ since v1.0.2 |
| `ReDim arr(5)` | ✅ since v1.0.2 |
| `obj.Field` as `ByRef` argument | ✅ since v1.0.2 (`Property Let` is called) |

The parameter now receives the **same slot** (`Rc<RefCell<VbaValue>>`) as
the caller's variable, so any write reaches the caller — exactly as in
Excel. A `ByVal` parameter (or a non-variable argument such as
`arr(2) + 1`) still gets a copy.

Still, `a = SortByColumn(a, 2)` is shown here because it is better style —
the caller can keep both orders:

```vba
Dim byName As Variant, byAge As Variant
byName = SortByColumn(a, 1)
byAge  = SortByColumn(a, 2)     ' both exist, `a` untouched
```

## Gotchas

- ⚠️ **`\` is integer division, `/` is not.** The pivot index uses
  `(lo + hi) \ 2`. With `/` you would get `1.5` and a runtime error when
  indexing.
- ⚠️ **A 2D array is `arr(row, col)`, not `arr(x)(y)`.** `LBound(a, 1)` /
  `UBound(a, 1)` are the rows; dimension 2 is the columns.
- **`ReDim tmp(...)` clears the array.** `ReDim Preserve` may only change
  the **last** dimension, so it cannot grow the row count of a 2D array —
  that is why the copy loop exists.
- **Sorting strings is case-sensitive** (`Option Compare Binary`):
  `"Bob"` sorts **before** `"alice"`. Add `UCase(...)` around the
  comparison, or `StrComp(..., vbTextCompare)`.
- **Mixed types compare surprisingly.** `"10" < "9"` is `True` (string
  compare), `10 < 9` is `False`. Make a column all numbers or all text.
- **Recursion depth** is O(log n) on average for quicksort, but O(n) for
  an already-sorted array with this pivot choice. `For`/`Do` loops are
  capped at 1,000,000 iterations; recursion is not, so a pathological
  input can still exhaust the stack.
- **Empty / single-element arrays**: `If lo >= hi Then Exit Sub` handles
  both. `UBound` of an empty array is `-1`.
- **`Erase a`** on a fixed array zeroes it; on a dynamic one it frees it.
  See `syntax/statements/_all.md`.

## A simpler sort for small data

For a dozen rows, an insertion sort is shorter and easier to verify:

```vba
Sub SortRows(a As Variant, col As Long)
    Dim i As Long, j As Long, k As Long
    Dim key As Variant, row As Variant
    For i = LBound(a, 1) + 1 To UBound(a, 1)
        ' copy row i into `row`
        ReDim row(LBound(a, 2) To UBound(a, 2))
        For k = LBound(a, 2) To UBound(a, 2)
            row(k) = a(i, k)
        Next k
        j = i - 1
        Do While j >= LBound(a, 1)
            If a(j, col) <= row(col) Then Exit Do
            For k = LBound(a, 2) To UBound(a, 2)
                a(j + 1, k) = a(j, k)
            Next k
            j = j - 1
        Loop
        For k = LBound(a, 2) To UBound(a, 2)
            a(j + 1, k) = row(k)
        Next k
    Next i
End Sub
```

It mutates in place — legal here, because it only **writes elements**
(`a(j+1, k) = ...`), never reassigns the whole variable.

## See also

- `arrays/_all.md` — index bases, `LBound`/`UBound` rules
- [Operators](../syntax/operators/_all.md) — `\` vs `/`
- `examples/03-arrays/sort_by_column.vba` — the full version this is
  based on (5 rows, 3 columns)
- `HANDOVER.md` — the `ByRef` limitation in detail
