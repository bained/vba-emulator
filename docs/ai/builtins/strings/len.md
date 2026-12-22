# Len

> `Len(string | varname) → Long`

Number of characters in a string, **or** the number of bytes needed to
store a typed variable.

| | |
|---|---|
| **Returns** | `Long`; `Null` if the argument is `Null` |
| **Excel** | identical for strings and expressions; differs for typed variables |
| **Emulator** | `src/builtins.rs` — `bi_len` |
| **Errors** | none |

## Example

```vba
Debug.Print Len("Hello")
Debug.Print Len("")
Debug.Print Len(Empty)
Debug.Print IsNull(Len(Null))
```

```
5
0
0
True
```

## Gotchas

- Counts **characters**, not bytes. `Len(ChrW(1046))` is `1`, though the
  UTF-8 encoding is 2 bytes.
- **`Len(Null)` returns `Null`**, not `0` and not an error. This is why
  `If Len(x) = 0 Then` is unsafe when `x` can be `Null` — test
  `IsNull(x)` first, or use `Len(x & "")`.
- `Len(Empty)` is `0`.

### `Len` on a number — the rule most people get wrong

Microsoft's documentation:

> *"Returns a Long containing the number of characters in a string or
> the number of **bytes required to store a variable**."*
>
> *"If varname is a **Variant**, Len treats it the same as a String and
> always returns the number of **characters** it contains."*

So the answer depends on **what you pass**:

| Code | Excel | Emulator |
|---|---|---|
| `Len(CLng(1))` — an *expression* | **1** (Variant → String) | **1** ✅ |
| `Len(42)` — a literal | **2** | **2** ✅ |
| `Dim i As Integer : Len(i)` — a *typed variable* | **2** (bytes) | 1 ❌ |
| `Dim i As Long : Len(i)` | **4** (bytes) | 1 ❌ |
| `Dim c As Currency : Len(c)` | **8** (bytes) | 1 ❌ |

**The emulator does not distinguish a typed variable from an
expression** — everything goes through the string conversion. So
`Len(expression)` is correct, but `Len(typedVariable)` returns the digit
count instead of the storage size.

This only matters if your code uses `Len` as a *size-of* operator, which
is rare outside binary file I/O. For measuring **text** (the common
case) the behaviour is correct.

**Workaround:** be explicit — `Len(CStr(x))` states that you want the
character count. `LenB` is not implemented.

⚠️ **Correction:** an earlier version of this file claimed Excel returns
4 for `Len(CLng(1))`. That was wrong — `CLng(1)` is an expression, so
Excel sees a Variant and returns the character count, `1`.

## See also

- [IsNull](../typecheck/isnull.md) — test before `Len`
- [Left](left.md), [Mid](mid.md), [Right](right.md)

