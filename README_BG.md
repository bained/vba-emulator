# vba-emulator

Минимален **Rust** интерпретатор на VBA за тестване на алгоритмичен VBA код **без Excel**.

Целта е да пишеш чист VBA (който работи и в реален Excel VBA editor), но да го тестваш автоматично от Rust на CI/локално.

📖 **[Документация](https://bained.github.io/vba-emulator/)** ·
🎓 **[Урок](https://bained.github.io/vba-emulator/tutorial.html)** ·
🤖 **[AI документация](https://bained.github.io/vba-emulator/ai/)** ·
📦 **[Изтегли v1.0.6](https://github.com/bained/vba-emulator/releases/latest)**

> 🇬🇧 **In English:** [`README.md`](README.md) — the primary README.

---

## 🤖 AI документация — за асистенти, не за разглеждане

`docs/ai/` е **копие на документацията, направено за машини**: 132
Markdown файла, по един на тема, така че AI асистент да изтегли точно
страницата, която му трябва, вместо да гадае.

**Разгледай я като сайт:**
**[bained.github.io/vba-emulator/ai](https://bained.github.io/vba-emulator/ai/)**
— преглед в браузъра, който рендира същите тези `.md` файлове със същия
Markdown енджин, който ползва GitHub. Без конвертиране, без build:
файловете в `docs/ai/` **са** сайтът.

Причината да съществува: VBA е езикът, за който езиковите модели
грешат най-**уверено**. Всяка страница записва какво този бинарник
наистина прави, измерено срещу реален Excel — включително поведенията,
които подвеждат **тихо**:

```vba
Dim r As Range
Set r = Range("A1")
Debug.Print "[" & r.Value & "]"     ' печата [] — без грешка, без предупреждение
```

**Започни от [`docs/ai/llms.txt`](docs/ai/llms.txt)** — карта на всички
103 вградени функции, 127 константи, изразите, операторите и 11-те
lint правила, по един ред на всяко, с абсолютни URL адреси, така че
линковете да работят през обикновен HTTP.

| Страница | Какво отговаря |
|---|---|
| [`llms.txt`](docs/ai/llms.txt) | картата на всичко |
| [`llms-full.txt`](docs/ai/llms-full.txt) | всичко в **един файл** (за чатове без fetch) |
| [`limits.md`](docs/ai/limits.md) | 🔴 **какво НЕ работи** — чети преди да пишеш код |
| [`ai-workflow.md`](docs/ai/ai-workflow.md) | как се пита, за да излиза правилен VBA |
| [`02-cli.md`](docs/ai/02-cli.md) | всеки флаг, всеки exit код |
| [`03-sandbox.md`](docs/ai/03-sandbox.md) · [`04-shell.md`](docs/ai/04-shell.md) | достъп до файлове и стартиране на процеси |
| [`05-lint.md`](docs/ai/05-lint.md) · [`06-objects.md`](docs/ai/06-objects.md) | 11-те правила; Collection, Dictionary, класове |
| [`builtins/`](docs/ai/builtins/) | по една страница на функция, с `_all.md` за цяла група |
| [`constants/`](docs/ai/constants/) · [`syntax/`](docs/ai/syntax/) | точни стойности; изрази, оператори, ключови думи |
| [`examples/`](docs/ai/examples/) | цели програми, всеки изход проверен |
| [`_FIXED.md`](docs/ai/_FIXED.md) | всеки открит бъг, с измерването |

**Всеки пример в `docs/ai/` е изпълнен** срещу бинарника и изходът му е
записан — затова документацията не може да показва код, който не работи.
Тест (`tests/readme_examples.rs`, `tests/doc_bugs.rs`) пада, ако пример
се разминае с бинарника.

### Входни точки за агенти

| Файл | За |
|---|---|
| [`AGENTS.md`](AGENTS.md) | междудоставчиковата конвенция — Claude, Codex, Cursor, Gemini, Copilot |
| [`CLAUDE.md`](CLAUDE.md) | Claude Code го чете директно |
| [`docs/ai/llms.txt`](docs/ai/llms.txt) | стандартът [llms.txt](https://llmstxt.org/) |

Дай на асистента `AGENTS.md` или `docs/ai/llms.txt` — и той има целия
език, измерените особености и списъка „това не го ползвай“.

---

## Какво прави (засега)

- ✅ **Lexer** — токени на VBA (Sub/Function/If/For/Do/...), стрингове с escaping (`""`), коментари (`'`), line-continuation (`_`).
- ✅ **Parser** — рекурсивен descent, приоритети като VBA (And/Or/сравнения/&/+/*/^).
- ✅ **Interpreter** — `Sub`/`Function`, `Dim`, `Let`/`Set`, `If/ElseIf/Else`, `For To Step`, `Do While/Until ... Loop`, `While ... Wend`, `Exit`, `Debug.Print`, `Debug.Assert`.
- ✅ **`Select Case` пълно** — `Case 1, 2, 3`, `Case 1 To 5`, `Case Is > x`, `Case Else`.
- ✅ **`With ... End With`** — `.prop = value` и `.Method args` вътре в блока.
- ✅ **`Type ... End Type` / `Enum ... End Enum`** — парсват се и се игнорират (без UDT instances за сега).
- ✅ **`Scripting.Dictionary`** — `CreateObject("Scripting.Dictionary")` + `.Add`, `.Item`, `.Exists`, `.Count`, `.Remove`, `.RemoveAll`, `.Keys`, `.Items`.
- ✅ **Class modules (`.cls`)** — разпознава `VERSION 1.0 CLASS` header, `BEGIN...END`, `Attribute VB_Name = "..."`, `Option Explicit`, `Public`/`Private`, `Property Get/Let/Set`. `module.class_name`, `module.is_class`, `ProcedureDef.kind`, `ProcedureDef.is_public`.
- ✅ **VBA семантика** — `True = -1`, `Empty + 0 = 0`, `Null` пропагира, banker's rounding за `CInt`.
- ✅ **Числови функции (21)** — `Abs`, `Int`, `Fix`, `Sqr`, `Round`, `Sgn`, `Log`, `Exp`, `Sin`, `Cos`, `Tan`, `Atn`, `Rnd`, `CInt`, `CLng`, `CDbl`, `CStr`, `Val`.
- ✅ **Стрингови функции (17)** — `Len`, `Left`, `Right`, `Mid`, `Trim`, `LTrim`, `RTrim`, `UCase`, `LCase`, `Chr`, `Asc`, `Replace`, `Split`, `Join`, `InStr`, `InStrRev`, `String`, `Space`, `StrReverse`, `StrComp`.
- ✅ **`Format`** — `"0.00"`, `"#,##0"`, `"0.0%"`.
- ✅ **Проверки** — `IsEmpty`, `IsNull`, `IsNumeric`, `TypeName`, `IIf`.
- ✅ **Масиви** — `Dim a(1 To 10)`, `Dim a(10)` (0-based), `Dim a()` (динамичен), `ReDim [Preserve]`, четене/запис `a(i)`, `LBound`/`UBound` (с размерност), `Array(...)`, `For Each x In arr`, истински `Split`/`Keys`/`Items`.
- ✅ **2D масиви** — `Dim a(1 To 5, 1 To 5)`, `Dim a(2, 2)` (0-based по двете), `a(i, j)` четене/запис, `ReDim [Preserve] a(1 To 5, 1 To 5)` (`Preserve` може да променя само последната размерност, както в VBA), `LBound(arr, dim)`/`UBound(arr, dim)`, ред-мажорно разположение.
- ✅ **`Collection`** — `New Collection`, `CreateObject("VBA.Collection")`, `.Add item [, key]`, `.Item(idx_or_key)` (1-based индекс или ключ), `.Count`, `.Remove`, `For Each`.
- ✅ **Запис по индекс/ключ** — `d(k) = v` и `Set d(k) = obj` за `Scripting.Dictionary` (добавя ключа, ако липсва), `Collection` (1-based) и масиви. Реален код: `Set result(modRoutes.RESULT_DATA) = info`.
- ✅ **`Like`** — `"abc123" Like "??###"` с `*`, `?`, `#`, `[abc]`, `[a-z]`, `[!abc]`. Option Compare Binary (case-sensitive).
- ✅ **Числови литерали** — `&HD8F0D8` (hex, 32-битов Long → `&HFFFFFFFF` = `-1`), `&H21B3`, `100#` / `1.5#` / `5!` / `7@` (суфикс за тип).
- ✅ **Обекти** — `Range("A1")`, `Cells(r, c)`, `ActiveCell` (плейсхолдъри; разширяем регистър).
- ✅ **`On Error` / `Err`** — `On Error GoTo <label>`, `On Error Resume Next`, `On Error GoTo 0`, `Resume`, `Resume Next`, `Label:`, `Err.Number`, `Err.Description`, `Err.Clear`, `Err.Raise`.
- ✅ **`Date` тип** — `VbaValue::Date(f64)` (OLE Automation serial, дни от 1899-12-30 + част от денонощието). `Now`, `Date`, `Time`, `Timer`, `Year/Month/Day/Hour/Minute/Second`, `Weekday([firstday])`, `WeekdayName`, `MonthName`, `DateAdd`, `DateDiff`, `DateSerial` (с навиване), `TimeSerial`, `DateValue`, `TimeValue`, `CDate`, `Format` с дати (`yyyy-mm-dd`, `dd.mm.yyyy`, `hh:nn:ss`, `dddd`, `mmm`, `AM/PM`). `Date + число` → `Date`, `Date - Date` → дни.
- ✅ **`.xlsm` / `vbaProject.bin` инспекция** — чита CFB (OLE compound) контейнера **без зависимости** и извлича списък на модулите (имена + вид); разпознава Class/Standard/Form/Document чрез `PROJECT` stream и name prefix.
- ✅ **MS-OVBA decompressor** — пълен decompressor по [MS-OVBA] §2.4.1.3 (`CompressedContainer`,
  chunk header, `BitCount = clamp(ceil(log2(pos)), 4, 12)`, copy tokens, 4096 B/chunk).
  Работи върху реален `.xlsm`: **38/38 модула, 7081 реда, 0 проблемни**.
  `--extract-all <dir>` записва всеки модул като `.bas`/`.cls`/`.frm`.


## Какво все още липсва

> Анализ върху реален корпоративен `.xlsm` (38 модула): **38 / 38 модула се парсват** ✅
> и **реалният код вече се ИЗПЪЛНЯВА** (виж „Изпълнение на реален код“ по-долу).
> Пълният отчет е в `HANDOVER.md` §1.0 и `TODO.md`.

| Липсва | Срещания | Статус |
|---|---|---|
| `Dim x As T: x = 1` (двоеточие като разделител) | **113** | ✅ работи |
| named args `:=` | **53** | ✅ работи |
| `Is` в израз (`x Is Nothing`) | **22** | ✅ работи |
| `Foo(...)(i)` — индекс върху върнат обект | **22** | ✅ работи |
| `Const X As Long = 1` | **18** | ✅ работи |
| `[A1]` bracket нотация | 2 | ✅ работи |
| `GoTo`, `Exit Property`, `Call obj.M(...)` | — | ✅ работи |
| `As New clsY` | **48** | ⚠️ парсва се; инстанция се създава при `Set` |
| **`With`-relative членове без скоби** (`.font.Bold = True`, `.Range(..).EntireRow.Delete`) | много | ✅ работи |
| **`With`-relative извиквания** (`.Cells(1,1).Value = x`, `.TextToColumns Destination:=…`, `Debug.Print .Count`) | много | ✅ работи |
| **`With <израз>`** (`With ws.Range("A2:A" & lastRow)`) | — | ✅ работи |
| **`Me.Field.Text`** (member верига след име/`)`) | **22** | ✅ работи |
| **default стойности на параметри** (`Optional s As String = ""`) | — | ✅ работи |
| **квалифициран тип на параметър** (`ByVal c As MSForms.ReturnBoolean`) | — | ✅ работи |
| **`ByRef arr() As Long`** (масив-параметър) | — | ✅ работи |
| **`(`...`)` след member call** (`Me.Range("A1:C9")(1, 2)`) | — | ✅ работи |
| **`[A1].Activate`** в statement позиция | — | ✅ работи |
| **типови суфикси** (`Mid$`, `Left$`, `n&`) | — | ✅ работи |
| **пропуснати аргументи** (`Err.Raise 5, , "msg"`) | — | ✅ работи |
| **продължение на ред след коментар** (`' … _`) | 1 | ✅ работи |
| `c(i)(j)` за Collection (за масив работи) | — | ❌ |
| `UDT` instances (`Type Point ... Dim p As Point`) | — | ✅ |
| `Enum` стойности като константи (`Color.Red`) | — | ✅ |
| **Кодировка на source** — `PROJECTCODEPAGE` → табличен кодек (CP1250–1258, CP874), собствен mini-regex за `VBScript.RegExp` | — | ✅ |
| Event handling, `UserForms`, `GoSub/Return`, Debugger, Immediate Window | — | ❌ |
| Числовите формати за дати (cell style) не се четат → дата идва като число | — | ❌ |
| **`Range.Value` връща остаряло кеширано число на формула** след промяна на зависима клетка | — | ✅ поправено |

**Резултат: 38 от 38 реални модула се парсват** (беше 23).

### Файлов I/O — `Open` / `Print #` / `Line Input #` ✅ (2026-12-21)

Това е **ядро на VBA** (не COM, не изисква отметка в `Tools → References`).

```vb
Sub Main()
    Dim f As Integer, s As String
    f = FreeFile
    Open "out.txt" For Output As #f
    Print #f, "line "; "glued"     ' → "line glued"  (; залепва без разделител)
    Write #f, "csv"; 42; True      ' → "csv",42,#TRUE#
    Close #f

    f = FreeFile
    Open "out.txt" For Input As #f
    Do While Not EOF(f)
        Line Input #f, s
        Debug.Print s
    Loop
    Close #f
End Sub
```

| Конструкт | Статус |
|---|---|
| `Open ... For Input/Output/Append/Binary/Random As #n` | ✅ |
| `Close #n` / `Close` (всички) | ✅ |
| `Print #n, a; b` (`;` залепва) | ✅ |
| `Write #n, ...` (кавички, `#TRUE#`, CRLF) | ✅ |
| `Line Input #n, s` | ✅ |
| `Input #n, a, b` (CSV с типизация) | ✅ |
| `EOF`, `LOF`, `Loc`, `FreeFile` | ✅ |
| `Dir`, `FileLen`, `Kill`, `FileCopy`, `MkDir`, `RmDir` | ✅ |
| `Get #` / `Put #` / `Seek #` | ✅ (1 байт — MVP) |
| `Lock` / `Unlock` | парсват се, игнорират се |

**🔴 Две забрани, измерени в реален Excel:**

```vb
Print #f, "A", "B"   ' ❌ COMPILE ERROR (запетая между аргументите)
Print #f             ' ❌ COMPILE ERROR (без аргументи)
Print #f, "A"; "B"   ' ✅ → "AB"
Print #f, ""         ' ✅ → празен ред
```

Това е разлика с `Debug.Print`, който **приема** `,` (табулация).

**Sandbox:** всички файлове се отварят в `$TEMP/vba_sandbox`. Абсолютен път
извън него → грешка. Така VBA код не може да пипа файловете на потребителя.

### `--lint` — предварителна проверка ПРЕДИ Excel ✅ (2026-12-21)

Всяко откритие от реален Excel е станало правило. Проверява кода **преди** да го инжектираш:

```bash
vba-emulator --lint Module1.bas            # показва проблемите
vba-emulator --lint --strict Module1.bas   # exit 1 и при предупреждение
```

```
ERROR L1 (line 15): `Type`/`Enum` е след първата процедура (ред 6).
                    Excel дава "Only comments may appear after End Sub".
ERROR L2: недекларирана променлива `x` в `BadCode` (има `Option Explicit`)
ERROR L3 (line 9): деление на нула с ЛИТЕРАЛИ е compile-time грешка в Excel
ERROR L4: `n = 40000` при `Dim n As Integer` — не се побира в 16-bit Integer
```

| ID | Правило | Какво казва Excel |
|----|---------|-------------------|
| **L1** | `Type`/`Enum` след процедура | `Only comments may appear after End Sub` |
| **L2** | Недекларирана променлива при `Option Explicit` | `Variable not defined` |
| **L3** | `1 / 0` с литерали | `Division by zero` — **compile-time** |
| **L4** | `Dim n As Integer` с литерал извън ±32768 | `Constant expression not representable` |
| **L5** | `Public Type` в `.bas` | runtime `0x800A9C68` през COM |
| **L6** | `Resume` без `On Error` | `Resume without error` |
| **L7** | Липсва `Option Explicit` | warning (не блокира) |
| **L8** | `Public Enum` в `.bas` | **ВИСИ** при COM `Application.Run` |

**L8 е доказано в реален Excel:** `.bas` с `Public Enum` кара Excel да отвори
VBE диалог и COM `Run` виси 45+ секунди. С `Private Enum` работи от първия път.
Това е по-лошо от грешка — няма съобщение, просто виси.

**⚠️ L2 е консервативен по дизайн.** Знае за имплицитните имена на VBA/Excel
(`Err`, `Application`, `ThisWorkbook`, `Cells`…), за имената на други процедури
в модула (рекурсия), за контроли на UserForm (`tbXxx`, `cbXxx`, `lstXxx`…).
Без това даваше 200+ фалшиви положителни на реалния проект.

**Надникнато в реалния проект:** `_BACK` копията на функциите викат оригинала от
друг модул — ако той се промени, `_BACK` прави друго. Реален технически дълг.

### Изпълнение на реален код ✅ (2026-12-21)
Реалният `modFunctions.bas` вече **се изпълнява**, не само парсва:

```vb
Function fnIsDate(dt As String) As Boolean
    Dim rgx As Object
    Set rgx = CreateObject("VBScript.RegExp")
    rgx.pattern = "[0-9]{2}[.][0-9]{2}[.][0-9]{4}"
    If rgx.test(dt) And IsDate(dt) Then fnIsDate = True Else fnIsDate = False
End Function
```

`fnIsDate("15.01.2024")` → `True`, `fnIsDate("hello")` → `False`.

| Какво | Статус |
|---|---|
| **Глобални константи** — `vbNewLine` (24×), `vbNullString`, `vbTab`, `vbCrLf`, `xlByRows` (17×), `xlPrevious` (16×), `xlUp` (14×), `xlValues` (10×), `vbExclamation` (11×), `vbInformation`, `xlWhole`, `xlPart`, `xlDelimited`, … (~80 константи) | ✅ |
| **Date literals** `#2024-01-15#`, `#1/15/2024 10:30#` | ✅ |
| **`IsDate` / `IsArray` / `IsObject` / `IsMissing` / `IsError` / `VarType`** | ✅ |
| **`CreateObject` регистър** (`objects::COM_OBJECTS`) + **`VBScript.RegExp`** — `.Pattern`, `.Global`, `.IgnoreCase`, `.Test`, `.Replace`, `.Execute` (собствен mini-regex, без crates) | ✅ |
| **`MsgBox` / `InputBox`** — не блокират в тест (логват в изхода) | ✅ |
| `Beep` / `DoEvents` / `Randomize` | ✅ (no-op) |

### Кодировки — за публичен проект ✅ (2026-12-21)

VBA модулите в `vbaProject.bin` са **ANSI байтове**, не UTF-8. Кой точно кодек,
казва `PROJECTCODEPAGE` в `dir` stream-а.

**Защо това е критично за публично репо:** същият байт значи различен знак.

| Байт | CP1251 (BG) | CP1252 (DE) | CP1250 (PL) |
|---|---|---|---|
| `0xE4` | `д` | `ä` | `ä` |
| `0xC0` | `А` | `À` | `Ŕ` |
| `0x85` | `…` | `…` | `…` |
| `0xA3` | `Ј` | `£` | `Ł` |

Преди: кодекът беше **хардкод CP1251** и покриваше само `0xC0..0xFF`. Резултат:
байт `0x85` (немско многоточие) **изчезваше** от изхода; немски/полски файлове
даваха активни грешни знаци.

Сега: **10 кодекa като данни**, таблица `[u16; 128]` на кодек:

| Кодек | Езици |
|---|---|
| CP1250 | полски, чешки, словашки, унгарски, румънски, хърватски |
| CP1251 | български, руски, украински, македонски |
| CP1252 | немски, френски, испански, италиански, португалски |
| CP1253 | гръцки |
| CP1254 | турски |
| CP1255 | иврит |
| CP1256 | арабски |
| CP1257 | литовски, латвийски, естонски |
| CP1258 | виетнамски |
| CP874 | тайландски |

**Многобайтови** (японски CP932, китайски CP936/950, корейски CP949, индийски
57002–57011) **не се поддържат умишлено** — кодекът се разпознава и се дава
**видимо предупреждение**, вместо тихо сгрешен текст.

```rust
// Разширяване: един const ред + ред в CODECS
pub const CP1250: Codec = Codec { id: 1250, name: "windows-1250", high: &CP1250_HIGH };
```

Проверено върху реален файл: **38/38 модула, 7081 реда** — и 4 модула станаха
**по-коректни** (върнато `…` на мястото на изчезнал знак).

### `Type ... End Type` (UDT) и `Enum` ✅ (2026-12-21)

```vb
Type Point
    x As Long
    y As Long
End Type

Type Person
    name As String
    age As Long
    born As Date
End Type

Enum Color
    Red            ' 0
    Green          ' 1
    Blue = 10      ' 10
    Cyan           ' 11  (auto-increment)
End Enum

Sub Main()
    Dim p As Point
    p.x = 3: p.y = 4
    Debug.Print p.x           ' 3
    Debug.Print TypeName(p)   ' Point

    Dim u As Person
    u.name = "Ivan"
    u.born = #1/15/1990#
    Debug.Print Year(u.born)  ' 1990

    Debug.Print Color.Blue    ' 10
    Debug.Print Red           ' 0   (без квалификация — както в VBA)
End Sub
```

| Възможност | Статус |
|---|---|
| `Dim p As Point` — инстанция с всички полета | ✅ |
| `p.x = 5` / `x = p.x` (member достъп) | ✅ |
| Типове на полетата (`Long`, `String`, `Date`, `Variant`) | ✅ |
| **Вложени UDT** (`inner As Inner`) | ✅ |
| `As String * 20` (fixed-length — `* 20` се игнорира) | ✅ |
| UDT като параметър (`Sub Show(p As Point)`) | ✅ |
| UDT в масив (`items(1) = it`) | ✅ |
| `TypeName(p)` → `"Point"` | ✅ |
| `Enum` с auto-increment и явни стойности (вкл. отрицателни) | ✅ |
| **`Enum` стойности като ИЗРАЗ** (`A = 1 + 2`, `Y = Base.X + 1`, `10 \ 3`, `10 Mod 3`) | ✅ |
| **Няколко члена на един ред** (`A = 1, B = 2`) | ✅ |
| `Enum` вътре в `.cls` модул | ✅ |
| `Color.Red` **и** `Red` | ✅ |
| `Select Case c: Case Red` | ✅ |
| Локална променлива с име на Enum член (печели променливата) | ✅ |

**Защо UDT instance е `VbaObject`:** така `p.x` минава през съществуващия
member път (същата инфраструктура като `Range.Value` и класовете) — без
дублиране на логика. `udt_name` пази името за `TypeName`.

### `Select Case` — Enum, диапазони и смесени списъци ✅ (2026-12-21)

```vb
Enum Color
    Red: Green: Blue = 10: Cyan        ' 0, 1, 10, 11
End Enum

Select Case k
    Case Red To Green                  ' ✅ Enum в диапазон (поправено)
    Case Blue, Cyan                    ' ✅ списък
    Case Is > 20                       ' ✅ сравнение
    Case 1, 3 To 5, Is > 10            ' ✅ СМЕСЕН списък (поправено)
    Case Else
End Select
```

| Възможност | Статус |
|---|---|
| `Case 1`, `Case 2`, `Case Else` | ✅ |
| `Case 1 To 5` (числови диапазони) | ✅ |
| **`Case Red To Green`** (Enum диапазон) | ✅ поправено |
| `Case Is < 8` / `Is = 10` / `Is > 10` | ✅ |
| `Case Red`, `Case Color.Red` (Enum) | ✅ |
| Отрицателни Enum (`Active = -1`) | ✅ |
| `Case "open"` (case-sensitive) | ✅ |
| **`Case 1, 3 To 5, Is > 10`** (смесен) | ✅ поправено |
| Без `Case Else` и без съвпадение → нищо не се изпълнява | ✅ |

### `On Error` / `Resume Next` — вложени процедури ✅ (2026-12-21)

**Поправен бъг:** `Resume Next` влизаше в безкраен цикъл при вложени
процедури. Причина: `last_error_at` беше глобално поле на `Interp` вместо
локално за процедурата → след връщане от вложена процедура сочеше към чужд ред.
Сега е локална променлива в `exec_procedure_body`.

### `Err.Raise` / `On Error` — 100% съвпадение с Excel ✅ (2026-12-21)

Пуснато и в емулатора, и в реален Excel 16.0: **25 от 25 реда съвпадат.**

| Възможност | Статус |
|---|---|
| `Err.Raise N, "Source", "Description"` — трите се пазят | ✅ |
| `Err.Raise N` без source/description → `"VBAProject"` + стандартен текст | ✅ |
| **`vbObjectError`** = `-2147221504` | ✅ |
| `Err.Raise vbObjectError + 513` → `-2147220991` (**отрицателен** номер) | ✅ |
| `Err.Number` / `Err.Source` / `Err.Description` | ✅ |
| `On Error Resume Next` / `GoTo` / `GoTo 0` / `Err.Clear` | ✅ |
| Стандартни номера: `1/0`→11, извън граници→9, вложени грешки→9001 | ✅ |

**6 бъга, намерени от реалния Excel:**

| # | Бъг | Преди | Сега |
|---|---|---|---|
| 1 | `Print #f` / `Open ... As #f` | Lexer грешка (третираше `#` само като дата) | ✅ |
| 2 | `vbObjectError` | липсваше | ✅ |
| 3 | `Err.Number` за отрицателни | `1` | ✅ `-2147220991` |
| 4 | `Err.Description` | `"Err#5000: msg"` | ✅ `"msg"` |
| 5 | `Err.Source` | винаги `""` | ✅ пази се |
| 6 | `coll(i)` | „неизвестна процедура" | ✅ `.Item(i)` |

### Реален тест срещу Excel ✅ (2026-12-21)

**Защо:** ако и емулаторът, и тестовете имат една грешка, никой не разбира. Затова
една и съща VBA програма се пуска по два пътя и изходите се сравняват.

```
tests/excel_live/LiveTest.bas  (чист ASCII, 11 секции, ~110 проверки)
        ├─> емулатор              → actual/emulator.txt
        └─> РЕАЛЕН Excel (COM)    → actual/excel.txt
                    ↓
        live-compare.sh → REPORT.txt
```

**Резултат: 107 / 110 реда съвпадат (97%).** Останалите са locale + съзнателни разлики.

| Намерен бъг | Преди | Excel | Сега |
|---|---|---|---|
| `-7 \ 2` | `-4` | `-3` | ✅ |
| `7 \ -2` | `-4` | `-3` | ✅ |
| `-7 Mod 3` | `2` | `-1` | ✅ |
| `-1 And 15` | `True` | `15` | ✅ |

Всичките 4 даваха **тихо грешен резултат** — не гърмяха, само смятаха грешно.

**Съзнателни разлики** (маркирани `@known`, тестът ги изключва):

| Разлика | Защо нашето е по-добре |
|---|---|
| `TypeName(5)` = `Long` vs `Integer` | Microsoft препоръчва `Long`: `Integer` е 16-bit, VBA го разширява скрито при аритметика (бавно + препълване при >32767) |

**Изисква:** Excel + „Trust access to the VBA project object model".

```powershell
# 1) реален Excel
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/excel-run.ps1
# 2) емулатор + diff
bash scripts/live-compare.sh
```

### Кеширане на формули ✅ (2026-12-21)

`.xlsx` пази формулата и **кеширания резултат**: `<f>A1+B1</f><v>30</v>`.
Четенето на `<v>` е правилно — докато никой не е пипал зависимостите.

**Проблемът, който решихме:**

```vb
Debug.Print Range("C1").Value      ' 30  — вярно (кеш от Excel)
Range("A1").Value = 100            ' C1 вече НЕ е 30!
Debug.Print Range("C1").Value      ' ПРЕДИ: 30 ❌ тихо грешно
                                   ' СЕГА:  Empty ✅
Debug.Print Range("C1").Text       ' #STALE! (видимо за човека)
```

| Възможност | Статус |
|---|---|
| Четене на `<f>` + `<v>` от `.xlsx` | ✅ |
| `.Value` връща кеша, докато е валиден | ✅ |
| **Запис в клетка инвалидира зависимите формули** (`A1`, `B1:B2`, `$D$1`, `Sheet!B1`) | ✅ |
| Несвързана клетка **не** пипа кеша | ✅ |
| `.Text` на остаряла формула → `#STALE!` (не празно) | ✅ |
| `ws.Calculate` → маркира всички (видимо, не тихо) | ✅ |
| Запис върху формула-клетка → формулата изчезва | ✅ |

**Защо НЕ пресмятаме формулите:** пълен formula engine е отделен проект
(стотици функции, dependency граф, circular refs). По-добре да маркираме
видимо, отколкото да върнем тихо грешно число — точно този клас бъгове се
откриват месеци по-късно.

- ❌ Едноредов `If x Then y Else z` (многоредов работи).
- ❌ `c(i)(j)` за Collection (за масив работи).
- ❌ `UDT` instances (`Type Point ... Dim p As Point`).
- ❌ `Enum` стойности като константи (`Color.Red`).
- ❌ Кирилица в извлечения source → `?` (кодекът се взима от `PROJECTCODEPAGE`, който не се чете).
- ❌ Event handling, `UserForms`, `GoSub/Return`, Debugger, Immediate Window.
- ❌ Числовите формати за дати (cell style) не се четат → дата идва като число.
- ❌ `Range.Value` не пресмята формули (връща кешираната стойност от файла).



## ⚠️ Правило за данни (важно за публичното репо)

**Нищо от реални клиентски/корпоративни `.xlsm` файлове не влиза в git.**

Това е правно изискване (външна интелектуална собственост), не само хигиена.
Защитено е на три нива:

1. `.gitignore` съдържа **изрични** правила (`scripts/_extracted/`, `*.xlsm`,
   `vbaProject.bin`, `scripts/_extracted/`, `scripts/_svc/`) — не разчита на
   wildcard.
2. `scripts/extract-real.sh` пише само в `scripts/_extracted/` (игнорирано).
3. Тестовете използват **само синтетични** данни (виж `examples/`).

Ако приносвате код: **не качвайте** извлечен VBA от реален файл. Направете
минимален пример, който показва конструкта.

## Използване

```bash
# единичен файл
cargo run -- examples/01-basics/hello.vba

# конкретна процедура
cargo run -- examples/01-basics/hello.vba FizzBuzz

# инспекция на .xlsm / vbaProject.bin
cargo run --example inspect_vba -- "път/до/xl/vbaProject.bin"
cargo run --example inspect_vba -- "път/до/xl/vbaProject.bin" --dump
```

### Инспекция на реален `.xlsm`

`.xlsm` е ZIP; вътре има `xl/vbaProject.bin` (OLE compound). Разархивирай с
PowerShell (няма нужда от допълнителни инструменти):

```powershell
Copy-Item 'file.xlsm' 'file.zip'
Expand-Archive -Force 'file.zip' -DestinationPath '_xlsm'
cargo run --example inspect_vba -- "_xlsm/xl/vbaProject.bin"
```

Изходът показва всички модули с име, вид (Class/Standard/Form/Document)
и размер.

### Библиотечно

```rust
use vba_emulator::Interp;

let mut interp = Interp::new();
interp.load(r#"
Sub Main()
    Debug.Print Factorial(6)
End Sub

Function Factorial(n As Long) As Long
    If n <= 1 Then Factorial = 1 Else Factorial = n * Factorial(n - 1)
End Function
"#).unwrap();
interp.call("Main", &[]).unwrap();
for line in interp.output.borrow().lines.iter() {
    println!("{}", line);
}
```

## Архитектура (разширяема без хардкод)

```
src/
  lexer.rs    // Токени. Ключови думи в KEYWORDS[], оператори в OP_TOKENS[]
  ast.rs      // AST типове
  parser.rs   // Токени → AST
  value.rs    // VbaValue: Empty, Null, Nothing, Int, Float, Str, Bool, Object
  env.rs      // Env (стек от scopes) + ProcedureTable
  builtins.rs // REGISTRY[] — добавяш функция с 1 ред
  objects.rs  // GLOBALS[] / CONSTRUCTORS[] — добавяш обект с 1 ред
  interp.rs   // Изпълнение
  main.rs     // CLI
```

### Как да добавиш нова вградена функция

1. Написваш `fn bi_myfunc(args: &[VbaValue]) -> VbaResult<VbaValue> { ... }`
2. Добавяш `("myfunc", bi_myfunc),` в `builtins::REGISTRY`.
3. Готово. Интерпретаторът автоматично я вижда.

### Как да добавиш нов обект

1. Написваш `fn ctor_myobj(args: &[VbaValue]) -> VbaResult<VbaObject> { ... }`
2. Добавяш `("myobj", ctor_myobj),` в `objects::CONSTRUCTORS` (или в `GLOBALS` за глобална променлива).

### Как да добавиш нов statement

1. Добавяш вариант в `ast::Stmt`.
2. Добавяш клон в `Parser::parse_stmt`.
3. Добавяш клон в `Interp::exec_stmt`.
4. Компилаторът ще ти покаже всички места, ако някое е забравено.

### Как да добавиш нов keyword

1. Вариант в `lexer::Keyword`.
2. Ред в `lexer::KEYWORDS`.

## Класове (`.cls`)

Файл със следния вид се парсва коректно:

```vb
VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsUser"
Option Explicit

Private mName As String

Public Sub Init(ByVal n As String)
    mName = n
End Sub

Public Property Get Name() As String
    Name = mName
End Property

Public Property Let Name(ByVal v As String)
    mName = v
End Property
```

Достъпно програмно:

```rust
let module = vba_emulator::parser::parse(&src)?;
assert!(module.is_class);
assert_eq!(module.class_name.as_deref(), Some("clsUser"));
for p in &module.procedures {
    println!("{} {:?} public={}", p.name, p.kind, p.is_public);
}
```

**Пълна ОО (работи):** `New`, `Me`, instance state (`Private mCount`), `obj.Prop = v`
(Property Let), `x = obj.Prop` (Property Get), `obj.Method args`, `Class_Initialize`,
`Set obj = Nothing`, sibling извиквания на `Private` функции, `TypeName(obj)`.

```vb
' В реалния Excel това са два модула: clsCounter (.cls) и Module1 (.bas)
Sub Main()
    Dim c As Object
    Set c = New clsCounter
    c.Increment
    c.Count = 100
    Debug.Print c.Report()      ' Count = 100, doubled = 200
End Sub
```

В емулатора пусни класа и драйвера заедно:

```bash
bash scripts/run-class.sh examples/04-oop/class_demo.cls examples/04-oop/class_driver.vba Main
```

```rust
let mut interp = vba_emulator::Interp::new();
interp.load(&std::fs::read_to_string("examples/04-oop/class_demo.cls")?)?;
interp.load(&driver_src)?;   // Sub Main() с `New clsCounter`
interp.call("Main", &[])?;
```
## Excel `.xlsx` (реални файлове)

```rust
let mut interp = Interp::new();
interp.load_workbook(&std::fs::read("data.xlsx")?)?;   // активен workbook
interp.load(&vba_src)?;
interp.call("Main", &[])?;
```

```vb
Sub Main()
    Dim ws As Object
    Set ws = Worksheets("Покупки")
    Debug.Print ws.Range("A1").Value          ' четене
    ws.Range("B1").Value = 42                 ' запис
    Debug.Print ws.UsedRange.Rows.Count

    Dim block                         ' диапазон → 2D масив (1-based)
    block = ws.Range("A1:C3").Value
    Debug.Print UBound(block, 1); UBound(block, 2)
End Sub
```

Демо с генериран файл:

```bash
bash scripts/run-xlsx.sh examples/05-real/tax_from_xlsx.vba Main
```

**Зависимости:** само `miniz_oxide` (+ `adler2`) за DEFLATE. Всичко останало
(ZIP структура, XML, Excel модел) е собствен код без crates.

## Тестове

```bash
cargo test
```

- **189 unit теста** (lexer x16, builtins x24, value, date x10, excel x22, extract/compress x11,
  extract/ole `vba_score` x6)
- **91 интеграционни теста** (source → output, включително .cls + ОО, Dictionary, Collection, With, Select Case, asserts, 1D/2D масиви, On Error/Err, дати, Excel `.xlsx`)
- **74 теста `parser_features`** — по един на конструкт от реалния VBA (виж по-долу)

**Общо 354 теста.**

**Важно:** интеграционните тестове изискват `--test-threads=1` (защото `Interp` не е Send):

```bash
cargo test --test integration -- --test-threads=1
```

### Какво е проверено върху реален корпоративен `.xlsm`

`scripts/extract-real.sh <file.xlsm>` извлича **38 модула / 7081 реда** в
`scripts/_extracted/` (файлът се подава като аргумент — виж DATA POLICY).
`scripts/verify-extract.sh` проверява, че **всеки** е чист VBA (започва с
`Attribute VB_Name`, завършва с `End Sub/Function/Property`, без контролни байтове):
**38/38 OK, 0 проблемни**.

`scripts/parse-report.sh` пуска **нашия парсер** върху всички извлечени модули:
**38/38 OK, 0 FAIL** (беше 23/38).

| Вид | Брой | Примери |
|-----|------|---------|
| **Class** (`.cls`) | 8 | `clsWrkld`, `clsDB`, `clsMeas` … |
| **Standard** (`.bas`) | 9 | `modUsers`, `modRooms`, `modKpi` … |
| **Form** (`.frm`) | 5 | `frmMngMeasurements`, `frmEditMeasurements`, `frmAddTask`, `frmEditTask`, `UserForm1` |
| **Document** | 1 | `ThisWorkbook` |
| **Other/ListObject** | 15 | `tUsers`, `tMeasurements`, `Rooms`, `Kpi`, `Workload`, etc. |


## Скриптове

| Скрипт | Предназначение |
|--------|----------------|
| `scripts/bootstrap.sh` | Еднократна подготовка (rustup компоненти, git config, cargo fetch) |
| `scripts/cargo-check.sh` | build + test + clippy + fmt |
| `scripts/test.sh` | build + lib + integration тестове (лог в `scripts/_test.log`); `test.sh lib` / `test.sh integ` |
| `scripts/test-one.sh <име>` | един интеграционен тест (лог в `scripts/_testone.log`) |
| `scripts/run-example.sh <file.vba> [proc]` | пуска `examples/*.vba` през емулатора |
| `scripts/cleanup-tmp.sh` | трие временни скриптове/логове |
| `scripts/fmt.sh` | `cargo fmt` + EOL нормализация + build, проверява 0 warnings |
| `scripts/normalize-eol.sh` | CRLF → LF за всички текстови файлове |
| `scripts/git-backup.sh "<msg>"` | `git add -A` + commit с `-F` (многоредово съобщение) |
| `scripts/quoting-lab.sh` | Тестов стенд за Git Bash кавички/PATH (26 теста) |
| `scripts/quoting-lab-git.sh` | Git commit кавички (10 теста) |
| `scripts/extract-real.sh` | Извлича 38-те модула от реалния `.xlsm` → `scripts/_extracted/` |
| `scripts/verify-extract.sh` | Проверява, че всеки извлечен модул е чист VBA → `scripts/_verify.txt` |
| `scripts/parse-report.sh` | Пуска парсера на всеки модул и групира грешките → `scripts/_parse.txt` |
| `scripts/scan-missing.sh` | Брои липсващите конструкции по вид → `scripts/_missing.txt` |
| `scripts/diagnose-real.sh <mod>` | Всички container кандидати за модул → `scripts/_diag.txt` |
| `scripts/dump-real.sh <mod>` | Показва source-а на един модул → `scripts/_vba.txt` |
| `scripts/status.sh` | Git + файлове + TODO → `scripts/_status.txt` |
| `scripts/head.sh <file> <s> <e>` | Показва диапазон редове → `scripts/_head.txt` |
| `scripts/build.sh` | Бърз `cargo build` с лог → `scripts/_build.log` |
| `scripts/parse-one.sh <file>` | Парсва един модул; при грешка показва реда + токените |
| `scripts/check.sh` | **Пълен пре-commit контрол**: build `--all-targets` + тестове + 47/47 (ако `_svc` има) + fmt + EOL |
| `scripts/real-project.sh <dir> [<xlsm>]` | **Входна точка за нов реален проект**: извлича + parse_report + точен ред за всеки FAIL |
| `scripts/svc-parse.sh [<dir>]` | parse_report върху извлечените модули → `scripts/_parse.txt` |
| `scripts/svc-one.sh <file>` | parse_one на един модул (точен ред + токени) |
| `scripts/svc-bisect.sh <file>` | **Бисекция по процедури** — реже файла и пуска префиксите през парсера |
| `scripts/expr-test.sh '<vba>'` | Тества малък VBA фрагмент (`\n` за нов ред) |
| `scripts/baseline.sh` | Снима базова линия → `scripts/_baseline/` |
| `scripts/progress.sh` | Сравнява текущото с базовата линия |
| `scripts/grep-src.sh <pat> [glob]` | Търсене в `src/`, `examples/`, `tests/` |
| `scripts/grep-mod.sh <pat> [file]` | Търсене в извлечените модули |

## Лиценз

MIT
