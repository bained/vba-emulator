# Objects — Collection, Dictionary, classes

> Three object kinds work: **`Collection`**, **`Dictionary`**, and your
> own **class modules** (`.cls`). They share `Set`, `New`, `IsObject`.

| Kind | Create with | `TypeName` (Excel) | `TypeName` (here) |
|---|---|---|---|
| `Collection` | `New Collection` | `Collection` | **`Object`** |
| `Dictionary` | `CreateObject("Scripting.Dictionary")` | `Dictionary` | **`Object`** |
| your `.cls` | `New MyClass` | `MyClass` | **`MyClass`** ✅ |

⚠️ `Collection`/`Dictionary` report **`"Object"`**, not their own names.
`VarType` is `9` (`vbObject`) for all three, `IsObject` is `True`.
Do not branch on `TypeName` for collections — use `IsObject` or track
the variable yourself.

## Collection

```vba
Sub Main()
    Dim c As Collection
    Set c = New Collection
    c.Add "a"
    c.Add "b"
    Debug.Print "count=" & c.Count      ' 2
    Debug.Print "item1=" & c.Item(1)    ' a
    Debug.Print "i1=" & c(1)            ' a  (default member)
End Sub
```

| Member | Notes |
|---|---|
| `.Add item[, key][, before][, after]` | 1-based; a duplicate **key** raises `Err 457` |
| `.Item(i)` | 1-based; out of range → `Err 1` (**Excel: 9**) |
| `.Count` | number of items |
| `.Remove(i)` | 1-based |
| `For Each` | works, in insertion order |
| default member `c(i)` | same as `c.Item(i)` |

⚠️ **`.Item(9)` on a 2-item collection gives `Err 1`**, not `Err 9`.
The out-of-bounds error is shared with arrays (`index out of bounds`).

⚠️ **`Collection` is 1-based. `Dictionary` keys are not numeric at all.**
Do not mix the two mental models.

## Dictionary

```vba
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "k", 1
    Debug.Print "count=" & d.Count        ' 1
    Debug.Print "exists=" & d.Exists("k") ' True
    Debug.Print "item=" & d.Item("k")     ' 1
    On Error Resume Next
    Err.Clear
    d.Add "k", 2
    Debug.Print "dup_err=" & Err.Number   ' 457
End Sub
```

| Member | Notes |
|---|---|
| `.Add key, value` | duplicate key → **`Err 457`** (measured) |
| `.Item(key)` **read** | missing key returns `Empty`; does **not** create it |
| `.Item(key) = v` **write** | missing key **is** created (measured: `Count` 0 → 1) |
| `.Exists(key)` | `True`/`False` — the guard you should use |
| `.Count` | number of pairs |
| `.Remove key` | **`Err 1`** if the key is missing (measured) |
| `.Keys` / `.Items` | **0-based** `Variant` arrays |
| `For Each v In d` | iterates the **values**, insertion order |
| numeric keys | `d.Add 1, "one"` then `d.Exists(1)` → `True` |

`Dictionary` is auto-registered: `CreateObject("Scripting.Dictionary")`
works with no `--allow-shell`.

⚠️ **`.Remove` on a missing key is an error here, but a no-op in Excel.**
Measured: `d.Remove "zz"` → `Err 1`. Guard it:

```vba
If d.Exists(k) Then d.Remove k
```

⚠️ **A read of a missing key does not create it.** Measured: after
`v = d.Item("nope")` on an empty dictionary, `Count` is still `0` and
`Exists` is `False`. Excel would have added the key. A **write**
(`d.Item("n") = …`) does create it, exactly as in Excel.

⚠️ **`Dim d As New Dictionary` does not work.** It fails at the first
`.Add` with `Runtime error: [Runtime] member_call on a non-object`.
Always use `Set d = CreateObject("Scripting.Dictionary")`.

⚠️ **`CompareMode` is accepted and ignored.** `d.CompareMode = 1`
(`TextCompare`) sets no error, but lookup stays binary:
`d.Add "a", 1` then `d.Exists("A")` is **`False`**.

⚠️ **`d.Item(k) = v` silently did nothing before v1.0.1** (bug 60). The
parser dropped the arguments. It works now, but old code that "worked"
because of the bug was never writing anything — verify it.

⚠️ **`IsObject(Nothing)` is `True`.** That is correct VBA: the variable
is still object-typed even though it holds no reference. `c Is Nothing`
is the identity test, and it is `False` before `Set`, `True` after.



## Class modules

A class lives in its own file beginning with `VERSION 1.0 CLASS`:

```vba
VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Account"
Option Explicit

Private mBal As Double

Public Property Get Balance() As Double
    Balance = mBal
End Property

Public Property Let Balance(v As Double)
    mBal = v
End Property
```

```vba
Sub Main()
    Dim a As Account
    Set a = New Account
    a.Balance = 50
    Debug.Print TypeName(a)      ' Account  ← the class name
    Debug.Print a.Balance        ' 50
End Sub
```

| Feature | Status |
|---|---|
| `Property Get/Let/Set` | ✅ works |
| `Private`/`Public` members | ✅ works |
| methods calling sibling methods | ✅ fixed in v1.0.1 (bug 59) |
| `TypeName` of an instance | ✅ the **class name** |
| `Class_Initialize` / `Class_Terminate` | ✅ |
| `Implements` / `WithEvents` / `Event` | parsed, **no effect** |

### 🔴 A class cannot be run from the CLI alone

The CLI takes **one** file, and a `VERSION 1.0 CLASS` file has no
`Sub Main`. Concatenating the class and the driver **also fails**:

```
Runtime error: [Runtime] unknown procedure/function/object: Main
```

You must load **two modules** through the Rust API:

```rust
i.load(&std::fs::read_to_string("Account.cls")?)?;   // the class
i.load(&std::fs::read_to_string("driver.vba")?)?;    // the caller
i.call("Main", &[])?;
```

This is why [examples/class-module.md](examples/class-module.md) shows a
Rust driver rather than a shell command.

## `Set` vs `=` on objects

| Statement | Meaning |
|---|---|
| `Set x = obj` | assign the **reference** |
| `x = obj` | error on most objects |
| `Set x = Nothing` | drop the reference |
| `x Is Nothing` | identity test; `Is` compares references |
| `x Is y` | `True` if the same instance |

There is **no `New` without `Set`** for an object:

```vba
Dim c As Collection
c.Add 1          ' Err 1 — not Err 91 (measured)
Set c = New Collection
c.Add 1          ' OK
```

⚠️ The error for an unset object is **`Err 1`**, not Excel's `Err 91`
(*Object variable or With block variable not set*).

## What does NOT exist

| Feature | Result |
|---|---|
| `CreateObject("WScript.Shell")` | no |
| `CreateObject("ADODB.*")` | no |
| `CreateObject("VBScript.RegExp")` | no — **no regex** |
| `TypeOf x Is MyClass` | not implemented |
| `Implements` (real interface dispatch) | parsed, no effect |
| `WithEvents` (event handlers) | parsed, never fired |
| `Collection` sorting | none — use array quicksort |
| `Dictionary.CompareMode` | accepted, ignored (always binary) |

`Scripting.FileSystemObject` works for a subset — file I/O routed through
the file table, so [03-sandbox.md](03-sandbox.md) still applies.

## Idioms that work

**Guard a Dictionary read** before changing a value:

```vba
If Not d.Exists(k) Then d.Add k, 0
d.Item(k) = d.Item(k) + 1
```

Both halves work here. The `Exists` check is still the right form: it
documents the intent, and it behaves identically in Excel, where the
unguarded `d.Item(k) = …` also adds the key automatically.

**Iterate a Collection:**

```vba
Dim v As Variant
For Each v In c
    Debug.Print v
Next v
```

**Sort Dictionary keys** — there is no built-in sort:

```vba
Dim ks As Variant
ks = d.Keys                         ' 0-based array
QuickSort ks, LBound(ks), UBound(ks)
```

## See also

- [examples/dictionary-usage.md](examples/dictionary-usage.md) — verified full programs
- [examples/class-module.md](examples/class-module.md) — a `.cls` + driver
- [builtins/typecheck/_all.md](builtins/typecheck/_all.md) — `TypeName`, `IsObject`, `VarType`
- [limits.md](limits.md) §3 — the full list of missing Office libraries
