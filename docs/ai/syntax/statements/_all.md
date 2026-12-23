# Statements — all of them

> 34 statement forms. Every example below was executed against the binary.

## Declarations

| Statement | Example |
|---|---|
| `Dim` | `Dim a As Long, b As String, c As Double` |
| `Dim` array, fixed | `Dim a(1 To 3) As Long`, `Dim b(10)` (0..10 — **11** elements) |
| `Dim` array, dynamic | `Dim a() As Long` |
| `Private` / `Public` | module-level only |
| `Const` | `Const LIMIT As Long = 10` (also `Private Const`) |
| `Type` … `End Type` | user-defined type (UDT) |
| `Enum` … `End Enum` | `Red = 1` etc. — **before** any procedure (lint L1) |
| `Static` | procedure-scope persistent variable |
| `Option Explicit` | force declaration (lint L2) |

```vba
Option Explicit

Private Type Point
    x As Long
    y As Long
End Type

Private Enum Colour
    Red = 1
    Green = 2
End Enum

Private Const LIMIT As Long = 10

Sub Main()
    Dim p As Point
    p.x = 1
    p.y = 2
    Debug.Print p.x & "," & p.y    ' 1,2
    Debug.Print Red & "," & Green  ' 1,2
    Debug.Print LIMIT              ' 10
End Sub
```

## Assignment

| Statement | Note |
|---|---|
| `x = value` | implicit `Let` |
| `Let x = value` | explicit (identical) |
| `Set obj = value` | **object** assignment (`Nothing`, `New`, Dictionary…) |
| `a(i) = value` | array / Dictionary element |
| `obj.Prop = value` | property `Let` |

⚠️ **`Set` for objects, plain `=` for values.** `Set x = 5` is a type
mismatch; `Set d = Nothing` is how you release an object.

## Arrays

| Statement | Example |
|---|---|
| `ReDim a(bounds)` | `ReDim a(0 To 2)` — **destroys** contents |
| `ReDim Preserve a(bounds)` | keeps contents; only the **last** dimension may change |
| `Erase a` | see below — depends on fixed vs dynamic |

### `Erase` — two behaviours

Microsoft: *"Erase recovers no memory for fixed-size arrays."*

| Array declared as | After `Erase` |
|---|---|
| `Dim a(1 To 3) As Long` | still an array, bounds `1..3`, elements **`0`** |
| `Dim s(1 To 2) As String` | still an array, elements **`""`** |
| `Dim v(0 To 1)` (Variant) | still an array, elements **`Empty`** |
| `Dim a() As Long` (dynamic) | **freed** — `ReDim` required before reuse |

```vba
Dim n(1 To 3) As Long
n(1) = 10
Erase n
Debug.Print n(1)                          ' 0
Debug.Print LBound(n) & ".." & UBound(n)  ' 1..3

Dim d() As Long
ReDim d(0 To 2)
Erase d
Debug.Print IsArray(d)                    ' True, but empty until ReDim
```

⚠️ Before 1.0.1 `Erase` always made the variable `Empty`, so
`LBound(a)` after `Erase` raised `Err 13` — `_FIXED.md` bug 58.

## Branching

| Statement | Note |
|---|---|
| `If … Then` (one line) | `If a = 5 Then Debug.Print "ok"` |
| `If … Then` / `ElseIf` / `Else` / `End If` | multi-line |
| `Select Case` / `Case` / `Case Else` / `End Select` | |
| `Case 4 To 6` | range |
| `Case "x", "y"` | list |
| `Case Is > 5` | comparison |
| `GoTo label` | `Label:` must be a `GoTo` target |

⚠️ **One-line `If` has no `End If`.** `If c Then x = 1 Else x = 2` on one
line is valid VBA and works here.

⚠️ **`GoSub` / `Return` / `On … GoSub` are NOT implemented** — use a
`Sub`.

## Loops

| Statement | Stops on |
|---|---|
| `For i = a To b [Step s]` `Next i` | |
| `For Each x In coll` `Next x` | array, Collection, Dictionary |
| `Do While cond` `Loop` | |
| `Do Until cond` `Loop` | |
| `Do` `Loop While cond` | post-test |
| `Do` `Loop Until cond` | post-test |
| `While cond` `Wend` | legacy form |
| `Exit For` / `Exit Do` | break out |
| `Exit Sub` / `Exit Function` / `Exit Property` | leave the procedure |

```vba
Dim i As Long, sum As Long
For i = 1 To 3 : sum = sum + i : Next i       ' 6
For i = 3 To 1 Step -1 : sum = sum + i : Next  ' 6

For Each i In Array(1, 2, 3) : sum = sum + i : Next   ' 6

i = 0 : Do While i < 3 : i = i + 1 : Loop             ' 3
i = 0 : Do : i = i + 1 : Loop Until i = 2             ' 2
i = 0 : While i < 2 : i = i + 1 : Wend                ' 2
```

⚠️ **`For` keeps the counter's declared type.** `Dim i As Long` stays
`Long`; a `Double` counter stays `Double` (`_FIXED.md` bug 48).

⚠️ **`For` caps at 1,000,000 iterations** and then errors — a guard
against an infinite loop hanging a test run.

## Procedures

| Statement | Note |
|---|---|
| `Sub name(args)` … `End Sub` | |
| `Function name(args) As T` … `End Function` | return by assigning to the name |
| `Property Get` / `Let` / `Set` | class modules |
| `Call name(args)` | explicit call |
| `name args` | bare call, **no parentheses** |
| `Exit Sub` / `Exit Function` | |

Parameter modifiers: `ByVal`, `ByRef` (the default), `Optional x = default`,
`ParamArray a()`, `Public`, `Private`, `Static`.

```vba
Private Function Square(n As Long) As Long
    Square = n * n
End Function

Private Sub Hello(name As String)
    Debug.Print "hello " & name
End Sub

Sub Main()
    Debug.Print Square(4)   ' 16
    Hello "Ada"             ' bare call, no parens
    Call Hello("Bob")       ' explicit
End Sub
```

✅ **`ByRef` has real reference semantics** (since v1.0.2) — every write
reaches the caller, exactly as in Excel:

```vba
Sub Fill(ByRef v As Variant)
    ReDim v(5)          ' the caller's array is resized
    v(0) = "a"
End Sub

Sub AddOne(ByRef n As Long)
    n = n + 1           ' the caller sees n + 1
End Sub
```

| Argument form | Reach back to the caller |
|---|---|
| `AddLot book, 10` (variable) | ✅ |
| `AddOne a(2)` (array element) | ✅ |
| `AddOne c.Total` (class field) | ✅ through `Property Let` if one exists |
| `ByVal x` | ❌ (a copy — as intended) |
| `AddOne n + 1` (expression) | ❌ (nothing to write back to) |

⚠️ **`Dim x As New Cls` is lazy** — the object is created on the first use
of `x`, not on the `Dim` line (Excel does the same).

## Output

| Statement | Note |
|---|---|
| `Debug.Print expr;` | **no** newline |
| `Debug.Print expr,` | tab to the next column |
| `Debug.Print` | blank line |
| `MsgBox "text"` | prints `[MsgBox] text` (no dialog) |
| `Debug.Assert cond` | no-op here |

⚠️ **`Print #` (file) accepts only `;`, not `,`** — a comma there is a
compile error in Excel (lint **L9**), and `Print #f` with no arguments is
**L10**.

## Error handling

| Statement | Note |
|---|---|
| `On Error GoTo label` | jump to a handler |
| `On Error Resume Next` | ignore and continue |
| `On Error GoTo 0` | disable the handler |
| `Resume` / `Resume Next` | leave the handler |
| `Err.Raise n, src, desc` | raise |

```vba
On Error GoTo Handler
Dim x As Long
x = 1 / 0
GoTo Done
Handler:
    Debug.Print "caught"; Err.Number
Done:
```

## File I/O statements

`Open … For mode As #n`, `Close`, `Print #`, `Write #`, `Line Input #`,
`Input #`, `Get #`, `Put #`, `Seek #`, `Lock`/`Unlock` (parse and ignore).
See `builtins/files/_all.md` — that page has the full semantics.

## What is NOT supported

| Missing | Why / workaround |
|---|---|
| `GoSub` / `Return` | use a `Sub` |
| `On … GoSub` | use `Select Case` |
| `DefInt`/`DefStr`/… | declare types explicitly |
| `Eqv`, `Imp` | `Not (a Xor b)`, `Not a Or b` |
| `Line`/`Circle`/`PSet` (forms) | no UI |
| `Stop` | use `Debug.Assert` or `Err.Raise` |
| `End` (terminate) | not supported — return from `Main` |
| `Declare` (API) | security |
| `Attribute` in code | only in extracted `.cls` headers |

## See also

- `syntax/operators/_all.md` — the 21 operators and their precedence
- `syntax/keywords/_all.md` — which words are reserved
- `05-lint.md` — L1–L11, the compile errors Excel would give
- `builtins/files/_all.md` — the file statements in detail
