# Class module — properties, methods, instances

> A `.cls` class with private fields, `Property Get`/`Let`, a method, and
> a sibling call. Two instances stay independent.

## The class (`clsAccount.cls`)

```vba
VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "clsAccount"

Option Explicit

Private mBalance As Double
Private mLog As String

Public Property Get Balance() As Double
    Balance = mBalance
End Property

Public Property Let Balance(v As Double)
    mBalance = v
End Property

Public Property Get History() As String
    History = mLog
End Property

Public Sub Deposit(amount As Double)
    mBalance = mBalance + amount
    mLog = mLog & "+" & CStr(amount)
End Sub

Public Sub Withdraw(amount As Double)
    mBalance = mBalance - amount
    mLog = mLog & "-" & CStr(amount)
End Sub

Public Function TryWithdraw(amount As Double) As Boolean
    If amount > mBalance Then
        TryWithdraw = False
    Else
        Withdraw amount
        TryWithdraw = True
    End If
End Function
```

## The driver

```vba
Option Explicit

Sub Main()
    Dim a As Object, b As Object
    Set a = New clsAccount
    Set b = New clsAccount

    Debug.Print "a.balance = " & a.Balance
    a.Deposit 100
    a.Deposit 50
    Debug.Print "a.balance = " & a.Balance
    Debug.Print "b.balance = " & b.Balance

    a.Withdraw 30
    Debug.Print "after withdraw = " & a.Balance
    Debug.Print "history = " & a.History

    Debug.Print "overdraw ok = " & a.TryWithdraw(1000)
    Debug.Print "balance = " & a.Balance

    Debug.Print "ok withdraw = " & a.TryWithdraw(20)
    Debug.Print "balance = " & a.Balance

    Set a = Nothing
    Debug.Print "is nothing = " & (a Is Nothing)
End Sub
```

```
a.balance = 0
a.balance = 150
b.balance = 0
after withdraw = 120
history = +100+50-30
overdraw ok = False
balance = 120
ok withdraw = True
balance = 100
is nothing = True
```

## Running a class **from the CLI**

⚠️ **The `vba-emulator` binary loads exactly one file**, and the second
positional argument is a **procedure name**, not a file:

```
vba-emulator app.vba          # runs Main from app.vba
vba-emulator app.vba Compute  # runs Compute
```

So a class and its driver must be loaded through the **library**, one
`load()` per module:

```rust
use vba_emulator::Interp;

let mut i = Interp::new();
i.load(&std::fs::read_to_string("clsAccount.cls")?)?;   // the class
i.load(&std::fs::read_to_string("driver.vba")?)?;       // the caller
i.call("Main", &[])?;
for line in i.output.borrow().lines.clone() {
    println!("{}", line);
}
```

Concatenating the two files into one **does not work**: a file that
starts with `VERSION 1.0 CLASS` is treated as a class module end to end,
so its `Sub Main` is not registered as a runnable procedure.

## Gotchas

- **`VERSION 1.0 CLASS` + `Attribute VB_Name` are required.** Without
  `Attribute VB_Name` the loader cannot name the class and refuses it.
- **`Set`, not `=`**, for objects: `Dim a As Object` then
  `Set a = New clsAccount`. Plain `a = New ...` is a type mismatch.
- **`Private` fields are per instance.** `a.Balance` and `b.Balance` are
  independent — see the `b.balance = 0` line.
- **`Property Get` returns by assigning to the property name**
  (`Balance = mBalance`). There is no `Return`.
- **`Property Let` vs `Set`** — `obj.Prop = 5` calls `Let`;
  `Set obj.Prop = obj2` calls `Set`. If the class has only `Let`, both
  use it.
- **`Class_Initialize` runs on `New`**, `Class_Terminate` on
  `Set x = Nothing` (if defined).
- **`x Is Nothing`** is `True` after `Set x = Nothing` — that is an
  identity test, not an equality test.
- ⚠️ **A method calling a sibling method now works.** It used to lose the
  write: `TryWithdraw` → `Withdraw` returned `True` but the balance did
  not change (`_FIXED.md` bug 59). Verify with the `ok withdraw` line
  above: `120 → 100`.

## What is not implemented

| Feature | Status |
|---|---|
| `Implements` (interfaces) | not supported |
| `Friend` members | parsed, treated as public |
| events (`Event`/`RaiseEvent`) | not supported |
| `Class_Terminate` on a cycle | no reference counting for cycles |
| multiple inheritance | VBA has none either |

## See also

- `06-objects.md` — Dictionary, Collection, and classes together
- [dictionary-usage.md](dictionary-usage.md) — the other object type
- `syntax/statements/_all.md` — `Set` vs `=`
- `_FIXED.md` bug 59
