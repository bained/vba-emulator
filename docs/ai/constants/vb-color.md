# `vb*` colour constants

> The eight `VbColorConstants`, in **BGR** order (as VBA stores colours).

| Constant | Value | Hex | Colour |
|---|---|---|---|
| `vbBlack` | **0** | `&H000000` | black |
| `vbRed` | **255** | `&H0000FF` | red |
| `vbGreen` | **65280** | `&H00FF00` | green |
| `vbYellow` | **65535** | `&H00FFFF` | yellow |
| `vbBlue` | **16711680** | `&HFF0000` | blue |
| `vbMagenta` | 16711935 | `&HFF00FF` | magenta |
| `vbCyan` | 16776960 | `&HFFFF00` | cyan |
| `vbWhite` | **16777215** | `&HFFFFFF` | white |

## Example

```vba
Sub Main()
    Debug.Print vbBlack
    Debug.Print vbRed
    Debug.Print vbGreen
    Debug.Print vbWhite
    Debug.Print Hex(vbRed)
    Debug.Print Hex(vbBlue)
    Debug.Print vbRed + vbGreen + vbBlue
End Sub
```

```
0
255
65280
16777215
FF
FF0000
16777215
```

## Gotchas

- ⚠️ **BGR, not RGB.** The **low** byte is red and the **high** byte is
  blue:
  ```
  &HBBGGRR   ← VBA / Windows COLORREF order
     ││└── red   (vbRed   = &H0000FF)
     │└─── green (vbGreen = &H00FF00)
     └──── blue  (vbBlue  = &HFF0000)
  ```
  So `RGB(255, 0, 0)` (red) equals `vbRed` = **255**, and `RGB(0, 0, 255)`
  (blue) equals `vbBlue` = **16711680**. Writing `&HFF0000` for red gives
  **blue**.
- **`vbGreen` is `&H00FF00` (full green), not Excel's default green
  `&H008000`.** They are different numbers; `vbGreen` is the bright one.
- **`RGB(r, g, b)` is NOT implemented** in the emulator.
  `RGB(255, 0, 0)` raises **`Err 35`** (`unknown procedure`) and the
  value is `Empty`. In Excel `RGB(255, 0, 0)` equals `vbRed` (255), so a
  module that builds colours with `RGB()` will not run here — either use
  the `vb*` constants or compute the number yourself:
  ```vba
  ' r | g<<8 | b<<16 — the same BGR packing RGB() does
  c = 255 Or (0 * 256) Or (0 * 65536)     ' = vbRed = 255
  ```
  (⚠️ `Or` on the shifted parts assumes non-negative single-byte
  components; for full generality use `r + g * 256 + b * 65536`.)
- **`vbYellow` is `&H00FFFF`** (red + green in BGR) — the hex looks like
  "cyan" in RGB order. That is the trap in one sentence.
- **Exact equality works** because the values are integers; `RGB()`
  returns the same integer. No floating-point comparison involved.
- **The emulator does not render colours.** These constants are values
  for code to pass around (e.g. `Font.Color = vbRed`); there is no
  object model to apply them to. See `limits.md`.
- **`Hex()` of a colour has no leading zeros** — `Hex(vbRed)` is `"FF"`,
  not `"0000FF"`. Pad if you need a 6-digit code:
  ```vba
  Debug.Print Right("000000" & Hex(vbRed), 6)   ' 0000FF
  ```

## Light / dark variants are not included

Only the eight base colours ship. Excel's `SystemColorConstants`
(`vbButtonFace`, `vbHighlight`, `vbWindowBackground`, …) and the
`vb3D*` set are **absent** — using them yields `Empty` (see
`_all.md`).

## See also

- [vb-enums.md](vb-enums.md) — `vbObjectError`, `VarType`, compare
- [vb-msgbox.md](vb-msgbox.md) — dialog styles and results
- [vb-files.md](vb-files.md) — file attributes
- [xl-enums.md](xl-enums.md) — the 47 `xl*` constants
- `math/hex.md` — `Hex()` of negative and large values
