# Operators — all of them

> 21 binary operators + 3 unary forms. Every value below was printed by
> the binary.

## Precedence (highest → lowest)

Straight from Microsoft's *Operator precedence* page, verified against
the emulator:

| Level | Operators | Assoc. | `4 ^ 2 ^ 2` style |
|---|---|---|---|
| 10 | `^` | **right** | `2 ^ 3 ^ 2` = **512** |
| 9 | `*` `/` | left | `2 * 3 ^ 2` = 18 |
| 8 | `\` (integer division) | left | |
| 7 | `Mod` | left | |
| 6 | `+` `-` | left | |
| 5 | `&` | left | `2 + 3 & 4` = `"54"` |
| 4 | `=` `<>` `<` `<=` `>` `>=` `Is` `Like` | left | |
| 3 | `Not` | **prefix, over comparisons** | `Not 1 = 2` = `True` |
| 2 | `And` | left | |
| 1 | `Or` | left | |
| 0 | `Xor` | left | |

**Unary `-`** binds tighter than `*` but **looser than `^`**:

```vba
-2 ^ 2      ' -4    ^ wins, then negate
(-2) ^ 2    '  4    parentheses win
```

## Example

```vba
Sub Main()
    Debug.Print 2 + 3 * 4
    Debug.Print 2 ^ 3 ^ 2
    Debug.Print -2 ^ 2
    Debug.Print 2 + 3 & 4
    Debug.Print 10 / 4
    Debug.Print 10 \ 4
    Debug.Print 7 Mod 3
End Sub
```

```
14
512
-4
54
2.5
2
1
```

## Arithmetic

| Operator | Meaning | Note |
|---|---|---|
| `+` | **add** | numeric only — `"1" + "2"` = `3`, `"a" + "b"` → **`Err 1`** |
| `-` | subtract | |
| `*` | multiply | |
| `/` | divide (always floating) | `10 / 4` = `2.5` |
| `\` | integer divide | **truncates toward zero**: `-7 \ 2` = `-3` |
| `Mod` | remainder | **takes the sign of the dividend**: `-7 Mod 3` = `-1`, `7 Mod -3` = `1` |
| `^` | power | `2 ^ 0.5` = `1.4142135623730951` |

⚠️ **`/` never gives an integer.** Use `\` when you want one. This is the
opposite of most languages' `int / int` rule.

⚠️ **`Mod` follows the dividend, not the divisor.** Rust's `%` agrees,
C's does not.

⚠️ **`+` does NOT concatenate.** It converts both sides to numbers. Two
non-numeric strings are `Err 1` (Type mismatch):

| Expression | Result |
|---|---|
| `"1" + "2"` | `3` |
| `"5" + 3` | `8` |
| `"a" + "b"` | **`Err 1`** (`Type mismatch`) |

Use `&` to join text — see below.

## Concatenation

| Operator | Meaning |
|---|---|
| `&` | concatenate **as strings** (`"a" & 1` = `"a1"`) |

- **Use `&`, not `+`, to join strings.** `+` adds when both sides look
  numeric (`"1" + "2"` = `3`) and raises `Err 1` when they do not
  (`"a" + "b"`).
- **`&` with `Null` gives `""`**, not `"Null"`: `"a" & Null` = `"a"`
  (`_FIXED.md` bug 33).
- **`&` is looser than arithmetic but tighter than comparison**:
  `1 + 2 & 3` = `"33"`, `"a" & "b" = "ab"` is a *comparison* of `"ab"`.

## Comparison

| Operator | Meaning |
|---|---|
| `=` | equal |
| `<>` | **not equal** (not `!=`) |
| `<` `<=` `>` `>=` | ordering |
| `Is` | **object reference** identity |
| `Like` | pattern match (`*`, `?`, `#`, `[abc]`, `[a-z]`, `[!abc]`) |

- **String comparison is case-sensitive** (`Option Compare Binary` is the
  default): `"abc" = "ABC"` is **`False`**, and `"abc" Like "a*"` is
  **`True`** but `"abc" Like "A*"` is **`False`**.
- **`Is` compares references, not values.** Microsoft: *"It does not
  compare objects or their values; it checks only to determine if two
  object references refer to the same object."*
- **`Like` and `Is` share comparison precedence but are not
  Comparisons** — do not chain them.

## Logical

| Operator | On `Boolean` | On integers (bitwise) |
|---|---|---|
| `Not` | logical NOT | `Not 10` = **`-11`** |
| `And` | AND | `3 And 5` = `1` |
| `Or` | OR | `3 Or 5` = `7` |
| `Xor` | exclusive OR | `3 Xor 5` = `6` |

⚠️ **`Not` on an integer is BITWISE.** `Not 10` is `-11`, not `0`.
So `If Not flags Then` does **not** mean "if flags is zero" — write
`If flags = 0 Then`.

**Truth table for `Not`:**

| `x` | `Not x` |
|---|---|
| `True` (`-1`) | `False` (`0`) |
| `False` (`0`) | `True` (`-1`) |
| `10` | `-11` (bitwise) |
| `0` | `-1` |

⚠️ **`Not` is a LOGICAL operator, not a unary arithmetic one.** It sits
**below** the comparisons:

```vba
Not 1 = 2        ' Not (1 = 2)  -> True
```

Before 1.0.1 this was parsed as `(Not 1) = 2` and gave `False` —
`_FIXED.md` bug 57.

no `Eqv` / `Imp` (they are not implemented)

## Assigning vs testing

| | Statement | Expression |
|---|---|---|
| `x = 5` | assignment (statement position) | — |
| `If x = 5 Then` | — | comparison |
| `Set obj = New X` | object assignment | — |
| `Let x = 5` | explicit assignment | — |

## The traps, in one line each

```
2 ^ 3 ^ 2   = 512, not 64            ^ is right-associative
-2 ^ 2      = -4,  not 4             ^ binds tighter than unary minus
Not 1 = 2   = True                   Not is below comparisons
Not 10      = -11                    Not on integers is bitwise
"1" + "2"   = 3                      + adds, never concatenates
"a" + "b"   = Err 1                  Type mismatch
"a" & 1     = "a1"                   & always concatenates
"a" & Null  = "a"                    not "aNull"
10 / 4      = 2.5                     / never truncates
10 \ 4      = 2                       \ truncates
-7 \ 2      = -3                      toward zero
-7 Mod 3    = -1                      sign of the dividend
7 Mod -3    = 1                       sign of the dividend
"a" = "A"   = False                   binary compare by default
a <> b                                not `!=`
```

## See also

- `syntax/statements/_all.md` — where these operators appear
- `syntax/keywords/_all.md` — which words are reserved
- `math/_all.md` — `Int`/`Fix`/`Round` for the *other* kinds of rounding
