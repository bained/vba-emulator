# Hello — the smallest real program

> Compute something, print it with `Debug.Print`, call a `Function`.

Paste this into any VBA editor (Word, Excel, Access) — it behaves
identically. No Excel objects, no forms, no references to enable.

```vba
Option Explicit

Sub Main()
    Dim i As Long, sum As Long
    For i = 1 To 10
        sum = sum + i
    Next i
    Debug.Print "sum 1..10 = " & sum

    Debug.Print "fizz(15) = " & FizzBuzz(15)
    Debug.Print "fizz(7)  = " & FizzBuzz(7)

    Debug.Print "factorial(6) = " & Factorial(6)

    Debug.Print "Int(-3.7) = " & Int(-3.7)
    Debug.Print "Fix(-3.7) = " & Fix(-3.7)
    Debug.Print "CInt(2.5) = " & CInt(2.5)
End Sub

Function FizzBuzz(n As Long) As String
    If n Mod 15 = 0 Then
        FizzBuzz = "FizzBuzz"
    ElseIf n Mod 3 = 0 Then
        FizzBuzz = "Fizz"
    ElseIf n Mod 5 = 0 Then
        FizzBuzz = "Buzz"
    Else
        FizzBuzz = CStr(n)
    End If
End Function

Function Factorial(n As Long) As Long
    If n <= 1 Then
        Factorial = 1
    Else
        Factorial = n * Factorial(n - 1)
    End If
End Function
```

```
sum 1..10 = 55
fizz(15) = FizzBuzz
fizz(7)  = 7
factorial(6) = 720
Int(-3.7) = -4
Fix(-3.7) = -3
CInt(2.5) = 2
```

Run it:

```
vba-emulator hello.vba            # runs Main
vba-emulator hello.vba Factorial  # runs Factorial, prints the result
vba-emulator --lint hello.vba     # check only
```

## What this example demonstrates

| Line | Idea |
|---|---|
| `For i = 1 To 10` | `Next i` (or bare `Next`) |
| `sum = sum + i` | `Dim sum As Long` starts at `0` |
| `FizzBuzz(15)` | a `Function` returns by **assigning to its own name** |
| `Mod` | `n Mod 15 = 0` |
| `Factorial(6)` | recursion works |
| `Int(-3.7)` = `-4` | **rounds toward negative infinity** |
| `Fix(-3.7)` = `-3` | **truncates toward zero** |
| `CInt(2.5)` = `2` | **banker's rounding** (round-half-to-even) |

## The three traps in this file

1. **`Int` and `Fix` differ only for negatives.** For positives both
   truncate. `Int(-3.7)` is `-4` because it floors.
2. **`CInt(2.5)` is `2`, not `3`.** VBA rounds half to **even**
   (2.5→2, 3.5→4). `CInt(3.5)` would print `4`. Use `Round` if you want
   the same rule with an explicit digit count.
3. **A `Function` returns by assigning its name**, not with `Return`.
   `Return` in VBA means "go back from a `GoSub`" — and `GoSub` is not
   supported here.

## Declaring types matters

`Option Explicit` at the top forces every variable to be declared; the
emulator's `--lint` then reports undeclared names as **L2**, which is
Excel's own *"Variable not defined"*. Leave it out and a typo in a
variable name becomes a silently-empty Variant.

```vba
Option Explicit
Sub Bad()
    total = 1        ' ERROR L2: undeclared variable `total`
End Sub
```

## See also

- [Operators](../syntax/operators/_all.md) — `Mod`, `\`, and precedence
- [Statements](../syntax/statements/_all.md) — loops and `If`
- [Int](../builtins/math/int.md), [Fix](../builtins/math/fix.md),
  [CInt](../builtins/math/cint.md) — the three rounding rules
- [CSV](csv-processing.md) — the next step: real files
