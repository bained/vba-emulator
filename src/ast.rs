//! Абстрактно синтактично дърво за VBA.
//!
//! AST-ът е **независим** от интерпретатора: парсерът го строи, интерпретаторът
//! го обхожда. Това позволява лесно да добавяш нови statement/expr варианти —
//! компилаторът ще ти покаже всички match-ове, които трябва да допълниш.

#[derive(Debug, Clone, PartialEq)]
pub enum Expr {
    Int(i64),
    Float(f64),
    Str(String),
    /// Дата-литерал `#2024-01-15#` — OLE serial (виж `date.rs`).
    DateLit(f64),
    Bool(bool),
    /// `Empty` — празната стойност. Като **аргумент** това е и „няма подаден
    /// аргумент“ (`Foo a, , c`): така парсерът пази позициите.
    Empty,
    /// Изрично подадена стойност `Empty` като аргумент (`Foo Empty, 0`).
    ///
    /// За VBA това е **подаден аргумент** със стойност `Empty` — `Foo Empty, 0`
    /// при `Sub Foo(a, b)` слага `Empty` в `a` и `0` в `b`. Празната позиция
    /// (`Foo , 0`) също е `Expr::Empty`, но е **друго нещо**: там параметърът
    /// няма стойност.
    ///
    /// Без това разграничение lint L13 съобщаваше „липсва параметър“ за
    /// валиден код (T212 **R22**, измерено 2026-12-24: `Two(Empty, 0)` и
    /// `Tax_DividendsSummary(Empty, 0)` се компилират в Excel). Интерпретаторът
    /// го оценява като `Empty` — същата стойност, само с различен произход.
    ExplicitEmpty,
    Null,
    /// `Nothing` — `Set x = Nothing`.
    Nothing,
    /// `Me` — референция към текущия екземпляр на класа.
    Me,
    Var(String),
    /// Извикване на функция (вградена или потребителска): `Name(args...)`.
    Call {
        name: String,
        args: Vec<Expr>,
    },
    /// Достъп до член/свойство: `obj.member` (напр. `Debug.Print`, `Range.Value`).
    Member {
        target: Box<Expr>,
        member: String,
    },
    /// Извикване на член с аргументи: `expr.Method(args)` — напр.
    /// `Worksheets("S").Range("A1")`, `r.Cells(1, 1)`.
    MemberCall {
        target: Box<Expr>,
        member: String,
        args: Vec<Expr>,
    },
    /// `New Collection`, `New Dictionary`, `New clsFoo` — създава обект.
    NewObject {
        type_name: String,
    },
    /// `expr(i)` / `expr(i, j)` — индексиране на стойност, която не е
    /// идентификатор: `fnFoo()(1)`, `dict.Items()(0)`, `coll(i)(j)`.
    Index {
        target: Box<Expr>,
        index: Vec<Expr>,
    },
    /// Named аргумент `Name:=value` — **само** в списък с аргументи.
    ///
    /// Почти навсякъде името е без значение (COM методите го игнорират), затова
    /// интерпретаторът вижда само `value` (`Expr::Named` се оценява като
    /// вътрешния израз — виж `Interp::eval`).
    ///
    /// **Защо все пак се пази:** `Foo(b:=2)` при `Sub Foo(a, b)` подава
    /// стойността на **втория** параметър. Преди името се изхвърляше и `2`
    /// ставаше първи аргумент — тихо грешен резултат, а `Foo(b:=2)` за
    /// `Sub Foo(a, b)` изобщо не можеше да се различи от липсващ аргумент
    /// (lint L13). Реалният код ползва `Find(What:="*")`,
    /// `Application.Run(..., Type:=1)`.
    Named {
        name: String,
        value: Box<Expr>,
    },
    Binary {
        op: BinOp,
        left: Box<Expr>,
        right: Box<Expr>,
    },
    Unary {
        op: UnOp,
        operand: Box<Expr>,
    },
    Paren(Box<Expr>),
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BinOp {
    Add,
    Sub,
    Mul,
    Div,
    IntDiv,
    Pow,
    Concat,
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
    And,
    Or,
    Xor,
    Mod,
    /// `x Is Nothing` / `x Is y` — референтно сравнение (VBA).
    Is,
    /// `str Like pattern` — wildcard сравнение (`*`, `?`, `#`, `[abc]`, `[!abc]`).
    /// Същата приоритетна група като `=`, `<>`, `<`, ... (4).
    Like,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum UnOp {
    Neg,
    Not,
}

#[derive(Debug, Clone, PartialEq)]
pub enum Stmt {
    /// `Dim x As Long, y As String`
    Dim { decls: Vec<Decl> },
    /// `x = expr` (implicit Let)
    ///
    /// `line` (1-based) е редът на statement-а; `0` = неизвестен. Ползва се от
    /// lint L13 (извикване-израз `x = Two(1)` трябва да води до реда).
    Assign {
        target: String,
        value: Expr,
        line: usize,
    },
    /// `Let x = expr`
    Let { target: String, value: Expr },
    /// `Set x = expr`
    Set { target: String, value: Expr },
    /// `obj.Prop = value` (Let → PropertyLet) или `Set obj.Prop = value`
    /// (→ PropertySet). `object` е изразът отляво на точката.
    MemberAssign {
        object: Expr,
        member: String,
        value: Expr,
        /// `true` за `Set obj.Prop = ...`
        is_set: bool,
    },
    /// `arr(i) = expr` (присвояване на елемент от масив). 1 или 2 индекса.
    IndexAssign {
        target: String,
        index: Vec<Expr>,
        value: Expr,
    },
    /// `Set d(k) = v` / `Let d(k) = v` — индексиран target с `Set`/`Let`.
    ///
    /// За разлика от `IndexAssign` (масив), тук target-ът обикновено е **обект**
    /// (Dictionary), затова семантиката е `d.Item(k) = v` — запис в обекта.
    /// `is_set` е `true` за `Set d(k) = ...`.
    ///
    /// Реален код (`modAppointments.bas`):
    /// ```vb
    /// Set result(modRoutes.RESULT_DATA) = info
    /// result(modRoutes.RESULT_MESSAGE) = problemText
    /// ```
    SetIndexAssign {
        target: String,
        index: Vec<Expr>,
        value: Expr,
        is_set: bool,
    },
    /// `d(k1)(k2) = v` / `Set d(k1)(k2) = obj` — **вложено** индексиране.
    ///
    /// `target` е произволен израз (`Index`/`Member` верига), затова не може да
    /// се изрази като `SetIndexAssign` (там target е просто име).
    ///
    /// Пример: `d("inner")("id") = "42"` — Dictionary вътре в Dictionary.
    IndexTargetAssign {
        target: Expr,
        value: Expr,
        is_set: bool,
    },
    /// `ReDim arr(bounds)` или `ReDim Preserve arr(bounds)`.
    ReDim {
        target: String,
        /// 1 или 2 двойки `(lower, upper)`.
        bounds: Vec<(Expr, Expr)>,
        preserve: bool,
    },
    /// `Erase arr` — **различно за фиксиран и динамичен масив**.
    ///
    /// learn.microsoft.com (Erase statement): *"Erase recovers no memory
    /// for fixed-size arrays. Erase sets the elements of a fixed array as
    /// follows: fixed numeric → 0; variable-length string → `""`;
    /// Variant → `Empty`; objects → `Nothing`."* А за динамичните:
    /// *"Erase frees the memory used by dynamic arrays."*
    ///
    /// Затова е отделен variant — интерпретаторът трябва да знае ДАЛИ
    /// масивът е фиксиран (виж `Interp::exec_stmt`). Преди беше
    /// `Assign { target, value: Empty }`, значи фиксиран масив изчезваше.
    Erase { target: String },
    /// Извикване като statement: `Foo bar, baz` / `Call Foo(bar, baz)`
    CallStmt {
        name: String,
        args: Vec<Expr>,
        /// Ред на извикването (1-based); `0` = неизвестен (AST, строен на ръка).
        ///
        /// Защо е на statement-а, а не на всяко `Expr`: AST-ът не пази позиция,
        /// а линтерът (L13 `Argument not optional`) трябва да каже **къде** е
        /// грешното извикване. Точното решение е `line` на всеки `Stmt`/
        /// `Expr`; тук е достатъчно за грешката, която иначе се виждаше чак
        /// в Excel (измерено 2026-12-24).
        line: usize,
    },
    /// `Debug.Print expr1; expr2, ...`
    DebugPrint { parts: Vec<Expr>, trailing: bool },
    /// `Debug.Assert cond` — при false логва assertion failure.
    DebugAssert { cond: Expr },
    /// `If cond Then ... [ElseIf ...] [Else ...] End If`
    /// Или едноредов `If cond Then stmt [Else stmt]`
    If {
        branches: Vec<(Expr, Vec<Stmt>)>,
        else_body: Option<Vec<Stmt>>,
        /// Редът на `If` (1-based); `0` = не е записан.
        ///
        /// Слага се **само** когато е нужен (линтер L13: извикване-израз в
        /// условието/`Case` няма собствен ред в AST-а). `0` не променя
        /// `PartialEq`, значи строения на ръка AST и тестовете остават
        /// същите.
        line: usize,
    },
    /// `For i = start To end [Step step] ... Next [i]`
    For {
        var: String,
        start: Expr,
        end: Expr,
        step: Option<Expr>,
        body: Vec<Stmt>,
    },
    /// `For Each x In arr ... Next [x]`
    ForEach {
        var: String,
        iterable: Expr,
        body: Vec<Stmt>,
    },
    /// `Do While cond ... Loop` / `Do ... Loop While cond` / `Do Until ... Loop`
    DoWhile {
        cond: Expr,
        body: Vec<Stmt>,
        until: bool,
        post: bool,
    },
    /// `While cond ... Wend`
    While { cond: Expr, body: Vec<Stmt> },
    /// `With expr ... End With` — всички `.name` вътре са `expr.name`.
    With { target: Expr, body: Vec<Stmt> },
    /// `With`-relative assignment: `.name = expr` (target е спрямо
    /// най-близкия `With` контекст).
    WithAssign { name: String, value: Expr },
    /// `With`-relative **верига**-присвояване: `.font.Bold = True`.
    /// `member` може да е `a.b.c`.
    WithMemberAssign { member: String, value: Expr },
    /// `With`-relative call: `.Method args`.
    WithCall { name: String, args: Vec<Expr> },
    /// `With`-relative израз-statement: `.Range(..).EntireRow.Delete`,
    /// `.Cells(1,1).EntireRow.Delete Shift:=xlUp`. `member` е пътят след
    /// `With`-target (`Range("A1:B5").EntireRow.Delete`).
    WithExprStmt { member: String },
    /// `Exit For` / `Exit Do` / `Exit Sub` / `Exit Function`
    Exit { kind: Option<String> },
    /// `Select Case subject` с `Case ...` клонове.
    SelectCase { subject: Expr, arms: Vec<CaseArm> },
    /// Празен ред/`:` — нищо.
    Nop,
    /// `Label:` — цел за `GoTo`/`On Error GoTo`.
    Label { name: String },
    /// `GoTo <label>` — безусловен скок.
    GoTo { label: String },
    /// Израз като statement — `Rooms.Range(...).EntireRow.Delete`,
    /// `Foo(...)(1) = x` и др. Стойността се игнорира.
    ExprStmt { expr: Expr },
    /// `On Error GoTo <label>` / `On Error Resume Next` / `On Error GoTo 0`
    OnError { kind: OnErrorKind },
    /// `Resume` / `Resume Next`
    Resume { kind: ResumeKind },

    // ------------------------------------------------------------------
    // Файлов I/O (VBA ядро — не COM, не изисква отметка в References)
    // ------------------------------------------------------------------
    /// `Open path For <mode> As #n [Len = x]`
    ///
    /// `path` е израз (обикновено конкатенация). `file_num` също е израз
    /// (`#f` където `f` е променлива, или `#1` литерал).
    Open {
        path: Expr,
        mode: OpenMode,
        file_num: Expr,
    },

    /// `Close #n` или `Close` (без номер — затваря ВСИЧКИ отворени файлове).
    CloseFiles { file_num: Option<Expr> },

    /// `Print #n, a; b, c` — разделител след последния аргумент (`;`/`,` или
    /// нищо). `;` = без интервал, `,` = табулация в колони.
    PrintFile {
        file_num: Expr,
        parts: Vec<Expr>,
        trailing: PrintSep,
    },

    /// `Write #n, a; b` — CSV с кавички около низовете.
    ///
    /// За разлика от `Print #`, `Write #` ВИНАГИ слага запетая между полетата
    /// и кавички около низовете; `True`/`False` се пишат с `#`.
    WriteFile { file_num: Expr, parts: Vec<Expr> },

    /// `Line Input #n, var` — чете ЦЯЛ ред (до CRLF).
    LineInputFile { file_num: Expr, target: String },

    /// `Input #n, var1, var2, ...` — чете CSV стойности с ТИПИЗАЦИЯ
    /// (низ в кавички → String, число → число, `#...#` → Date).
    InputFile {
        file_num: Expr,
        targets: Vec<String>,
    },

    /// `Seek #n, pos` — позиционира файловия указател (1-based).
    SeekFile { file_num: Expr, pos: Expr },

    /// `Get #n, [pos], var` — чете `Len(var)` байта (binary).
    /// `pos` = `None` означава „от текущата позиция“.
    GetFile {
        file_num: Expr,
        pos: Option<Expr>,
        target: String,
    },

    /// `Put #n, [pos], expr` — пише байтовете на `value` (binary).
    PutFile {
        file_num: Expr,
        pos: Option<Expr>,
        value: Expr,
    },
}

/// Режим на `Open ... For <mode>`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum OpenMode {
    /// `For Input` — четене, файлът трябва да съществува.
    Input,
    /// `For Output` — писане, създава/презаписва.
    Output,
    /// `For Append` — писане в края, създава ако липсва.
    Append,
    /// `For Binary` — произволен достъп (`Get`/`Put`/`Seek`).
    Binary,
    /// `For Random` — записи с фиксирана дължина (`Len = n`).
    Random,
}

impl OpenMode {
    pub fn as_str(self) -> &'static str {
        match self {
            OpenMode::Input => "Input",
            OpenMode::Output => "Output",
            OpenMode::Append => "Append",
            OpenMode::Binary => "Binary",
            OpenMode::Random => "Random",
        }
    }
}

/// Разделител след `Print #n, ...`.
///
/// **ИЗМЕРЕНО В РЕАЛЕН EXCEL (2026-12-21):**
/// `Print #` приема **само** `;` като разделител между аргументите.
/// Запетая между аргументите е **COMPILE ERROR** (линтер L9).
/// `Print #f` без аргументи също е **COMPILE ERROR** (линтер L10).
/// Затова `Comma` вариантът НЕ съществува — той е грешка, не разделител.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PrintSep {
    /// Нищо след последния аргумент → нов ред (CRLF).
    Newline,
    /// `;` след последния → БЕЗ нов ред (следващият `Print #` продължава).
    Semicolon,
}

/// Видове `On Error`.
#[derive(Debug, Clone, PartialEq)]
pub enum OnErrorKind {
    /// `On Error GoTo <label>`
    GoTo(String),
    /// `On Error Resume Next`
    ResumeNext,
    /// `On Error GoTo 0` — изключва handler-а
    GoToZero,
}

/// Видове `Resume`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ResumeKind {
    /// `Resume` — рестартира statement-а, който е гръмнал
    Normal,
    /// `Resume Next` — продължава със следващия
    Next,
}

#[derive(Debug, Clone, PartialEq)]
pub struct Decl {
    pub name: String,
    /// "Long", "String" и т.н. или None за Variant.
    pub type_name: Option<String>,
    /// `Dim a(1 To 10)` / `Dim a(1 To 5, 1 To 5)` — граници `(lower, upper)`
    /// по размерност. `None` = не е масив.
    pub bounds: Option<Vec<(Expr, Expr)>>,
    /// `Dim a()` — динамичен масив (ще се оразмери с `ReDim`).
    pub dynamic: bool,
    /// `Dim x As Long` без инициализатор се инициализира по подразбиране.
    pub init: Option<Expr>,
    /// `Dim x As New <Клас>` — VBA създава инстанцията **при първо ползване**
    /// (lazy). Без флага `type_name` се губеше (`New` е ключова дума), значи
    /// `Dim c As New CostBook` даваше `c = Empty` и `c.Lot` гърмеше с
    /// `member_call on a non-object`.
    ///
    /// Изпълнението: `Stmt::Dim` не създава обект веднага; първият достъп
    /// до името (`Expr::Var`) го създава (`Interp::autonew`).
    pub as_new: bool,
}

/// Потребителски тип (`Type Point ... End Type`) — VBA UDT.
///
/// Използва се за `Dim p As Point`: създава се инстанция с всички полета,
/// инициализирани по подразбиране. `p.x = 5` / `x = p.x` работят през
/// нормалния member път (UDT instance е `VbaObject`, виж `objects.rs`).
#[derive(Debug, Clone, PartialEq)]
pub struct UdtDef {
    /// Име на типа (`Point`).
    pub name: String,
    /// Полета в реда на дефиницията.
    pub fields: Vec<Decl>,
}

#[derive(Debug, Clone, PartialEq)]
pub enum CaseClause {
    /// `Case 1, 2, 3`
    Values(Vec<Expr>),
    /// `Case 1 To 5`
    Range(Expr, Expr),
    /// `Case Is > 5`
    Is(BinOp, Expr),
    /// `Case Else`
    Else,
    /// Смесен списък: `Case 1, 3 To 5, Is > 10` — съвпада, ако ЛОЙ от
    /// вътрешните клаузи съвпадне. VBA позволява такива комбинации.
    AnyOf(Vec<CaseClause>),
}

/// Един `Case ...` клон с неговото тяло.
#[derive(Debug, Clone, PartialEq)]
pub struct CaseArm {
    pub clause: CaseClause,
    pub body: Vec<Stmt>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ProcedureKind {
    Sub,
    Function,
    PropertyGet,
    PropertyLet,
    PropertySet,
}

impl ProcedureKind {
    /// `true` за процедури, които връщат стойност (Function, PropertyGet).
    pub fn returns_value(self) -> bool {
        matches!(self, ProcedureKind::Function | ProcedureKind::PropertyGet)
    }
}

#[derive(Debug, Clone, PartialEq)]
pub struct ProcedureDef {
    pub name: String,
    pub params: Vec<String>,
    /// `true`, когато **последният** параметър е `ParamArray`.
    ///
    /// VBA: `Function Sum(ParamArray nums() As Variant)` — всички останали
    /// аргументи се събират в масив и се подават като един параметър `nums`.
    ///
    /// Пазим го като отделен флаг (а не като част от `params`), за да остане
    /// `params: Vec<String>` непроменен за всички останали места в кода.
    pub has_param_array: bool,
    /// Default стойности за `Optional` параметри, по позиция.
    ///
    /// VBA: `Function Greet(n As String, Optional g As String = "Hello")` —
    /// извикването `Greet("Ada")` трябва да даде `g = "Hello"`. Без това
    /// `g` ставаше `Empty` и резултатът беше `", Ada"` вместо `"Hello, Ada"`.
    ///
    /// `None` за позиции без default. Пази се като `Expr` (изразът от
    /// декларацията) и се оценява при всяко извикване.
    pub param_defaults: Vec<Option<Expr>>,
    /// `true` за всеки параметър, който е **`ByRef`** (или без модификатор —
    /// това е подразбиращото се в VBA).
    ///
    /// **Защо е нужно:** VBA подава `ByRef` параметрите по референция. Без
    /// този флаг `Sub AddLot(ByRef b As Variant)` получаваше копие, записваше
    /// в него и промяната **изчезваше без грешка** — тихо грешен резултат
    /// (`qty=0` вместо `10`). Виж `Interp::bind_params`.
    ///
    /// Дължината е винаги `params.len()` (`true` = ByRef).
    pub param_byref: Vec<bool>,
    /// `true` за всеки параметър, деклариран с `Optional`.
    ///
    /// **Защо е нужно:** без него `Optional` се изхвърляше при парсване и
    /// `param_defaults[i] == None` не можеше да различи „задължителен без
    /// default" от „Optional без default". `Sub Two(a, b)` извикано като
    /// `Two 1` минаваше тихо, а Excel дава compile error
    /// *`Argument not optional`* (измерено, 2026-12-24). Виж lint L13.
    ///
    /// Дължината е винаги `params.len()` (`true` = Optional).
    pub param_optional: Vec<bool>,
    pub kind: ProcedureKind,
    /// `true` ако е декларирана като `Public` (или без модификатор)
    pub is_public: bool,
    pub body: Vec<Stmt>,
    /// Редът на декларацията на процедурата (1-based); `0` = неизвестен.
    /// Нужен е на lint L13 за извикване-израз, за което AST-ът не пази ред.
    pub line: usize,
}

#[derive(Debug, Clone, PartialEq, Default)]
pub struct Module {
    /// `true`, ако е `.cls` (започва с `VERSION 1.0 CLASS`)
    pub is_class: bool,
    /// Име на класа от `Attribute VB_Name = "..."` (ако има)
    pub class_name: Option<String>,
    /// `Option Explicit` е обявен в модула (изисква декларации).
    pub has_option_explicit: bool,
    /// Module-level декларации (`Private mCount As Long`, `Dim x As Long`).
    /// Използват се като полета на инстанцията, когато модулът е клас.
    pub decls: Vec<Decl>,
    pub procedures: Vec<ProcedureDef>,
    /// `Type Point ... End Type` — потребителски типове (UDT).
    pub udts: Vec<UdtDef>,
    /// `Enum Color ... End Enum` — стойности като глобални константи.
    /// Пази се и `Member`, и `EnumName.Member` (както в VBA).
    pub consts: Vec<(String, crate::value::VbaValue)>,
    /// Редове, на които започват `Type`/`Enum` дефинициите (1-based).
    /// Използва се от `lint` за правилото „Type/Enum преди процедурите".
    pub type_enum_lines: Vec<usize>,
    /// Редът на първата процедура (1-based). `None`, ако няма процедури.
    /// Използва се от `lint` за правилото „Type/Enum преди процедурите".
    pub first_proc_line: Option<usize>,
    /// Тип на декларацията за `Type` (за L5: `Public Type` в `.bas`).
    pub udt_visibility: Vec<(String, bool)>,
    /// Редовете на **всички** module-level декларации (`Dim`, `Const`,
    /// `Public`/`Private Const`), 1-based — по една стойност за всяка
    /// декларация, в реда на `module.decls`.
    ///
    /// **Защо е нужно:** `Type`/`Enum` имаха `type_enum_lines`, но `Dim`/
    /// `Const` не записваха ред. Затова `Public Const X = 27` **след** `End
    /// Sub` минаваше и `--lint`, и изпълнението, а Excel отказва да компилира
    /// с *`Only comments may appear after End Sub`* (измерено, 2026-12-24).
    /// Виж lint L1.
    pub decl_lines: Vec<usize>,
    /// Редовете на всяка процедура (`Sub`/`Function`/`Property …`), 1-based —
    /// по една стойност на процедура, **в реда на `module.procedures`** (без
    /// вътрешния `MODULE_FIELD_MARKER`; за него стойността е `0`).
    ///
    /// **Защо е нужно:** Реалното правило на Excel е за **ред на блоковете**:
    /// след `End Sub` може да има само коментари, значи **втора процедура
    /// също е грешка** (`Sub A … End Sub` + `Sub B … End Sub` на module level;
    /// измерено 2026-12-24). Без ред не може да се разбере, че `Sub B` е след
    /// `End Sub` на `A` — парсерът ги приема и двоицата е валиден модул за
    /// него (`known_subs` дори зависи от това). Виж lint L1.
    pub proc_lines: Vec<usize>,
    /// Видимост на `Enum` декларациите (за L8: `Public Enum` в `.bas` →
    /// реален Excel **виси** при COM `Application.Run` — по-лошо от грешка).
    pub enum_visibility: Vec<(String, bool)>,
}
