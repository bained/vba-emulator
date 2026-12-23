# Dictionary — count, look up, iterate

> `CreateObject("Scripting.Dictionary")`: `Exists`, `Add`, `Item`,
> `Keys`, `Count`, `For Each`.

```vba
Option Explicit

Sub Main()
    Dim counts As Object
    Set counts = CreateObject("Scripting.Dictionary")

    Dim words As Variant
    words = Split("the cat and the dog and the bird", " ")

    Dim i As Long, w As String
    For i = LBound(words) To UBound(words)
        w = words(i)
        If counts.Exists(w) Then
            counts.Item(w) = counts.Item(w) + 1
        Else
            counts.Add w, 1
        End If
    Next i

    Debug.Print "distinct = " & counts.Count
    Debug.Print "the = " & counts("the")
    Debug.Print "cat = " & counts("cat")

    Dim k As Variant
    For Each k In counts.Keys
        Debug.Print k & " -> " & counts(k)
    Next k
End Sub
```

```
distinct = 5
the = 1
cat = 1
the -> 1
cat -> 1
and -> 1
dog -> 1
bird -> 1
```

## Sorting the keys

`Dictionary` has **no** sort. Copy the keys to an array and sort that:

```vba
Dim keys As Variant, tmp As String, i As Long, j As Long
keys = counts.Keys
For i = LBound(keys) To UBound(keys) - 1
    For j = LBound(keys) To UBound(keys) - 1
        If keys(j) > keys(j + 1) Then
            tmp = keys(j): keys(j) = keys(j + 1): keys(j + 1) = tmp
        End If
    Next j
Next i
Debug.Print "sorted = " & Join(keys, ",")     ' and,bird,cat,dog,the
```

`> ` on strings is a **case-sensitive** comparison (`Option Compare
Binary`), so `"Bob"` sorts before `"alice"`.

## Gotchas

- **`Set` is required.** `Dim d As Object` then `Set d = CreateObject(...)`.
  `d = CreateObject(...)` is a type mismatch.
- **A missing key is `Empty`, not an error** — but only when read on a
  Variant. `If d("nope") = "" Then` is `True` for a *missing* key **and**
  for one stored as `""`. Use `.Exists` first:
  ```vba
  If d.Exists("nope") Then ...
  ```
- **`.Add` on an existing key raises Err 457** (*"This key is already
  associated with an element of this collection"*). `.Item(k) = v`
  overwrites silently.
- **`Keys` is a fresh array each time** — modifying it does not change
  the dictionary.
- **Insertion order is preserved** when iterating, as in VBA. Do not rely
  on it for output meant to be compared — sort first.
- **Keys are case-sensitive by default.** `d("Key")` and `d("key")` are
  two entries. `CreateObject("Scripting.Dictionary")` in Excel has
  `CompareMode`; the emulator's stub keeps binary compare.
- **`Remove` and `RemoveAll` work**, and `Count` reflects them.

## What is NOT implemented

| Member | Status |
|---|---|
| `CompareMode` | not emulated (binary compare) |
| `.Items` | available (returns the values) |
| `d.Add` with 1 argument | needs both key and item |
| persistence | no file format |

Only the members the test corpus needed are implemented. A call to an
unknown member raises a runtime error naming it, so it fails loudly
rather than returning `Empty`.

## See also

- [Split](../builtins/strings/split.md) — the source of the keys here
- [Join](../builtins/strings/join.md) — used to print the sorted keys
- [IsEmpty](../builtins/typecheck/isempty.md) — what a missing key returns
- [CSV](csv-processing.md) — a Dictionary + files together
