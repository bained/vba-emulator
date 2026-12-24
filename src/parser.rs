//! Парсер за VBA с рекурсивен descent.
//!
//! Токени → AST. Използваме `Parser` със state (позиция + tokens).
//!
//! **Разширяване:** за нов statement — добавяш клон в `parse_stmt`. За нов
//! оператор — в `infix_bp`. За нов приоритет — в `PRECEDENCE` таблицата.
//!
//! Покритие:
//! - `Sub`/`Function` дефиниции.
//! - `Dim x As Long`, `Let`, `Set`, `x = ...`.
//! - `If ... Then ... [Else/ElseIf] ... End If` (многоредов).
//! - `For i = a To b [Step s] ... Next [i]`.
//! - `Do While/Until ... Loop` и `Do ... Loop While/Until`.
//! - `While ... Wend`.
//! - `Debug.Print a; b, c`.
//! - `Select Case ... Case ... End Select` (базово).
//! - `Exit For/Do/Sub/Function`.
//! - Изрази с приоритети като VBA.

use crate::ast::*;
use crate::error::{VbaError, VbaResult};
use crate::lexer::{Keyword, Op, Token};
use crate::value::VbaValue;

pub struct Parser {
    tokens: Vec<Token>,
    pos: usize,
    /// Имена (lowercase) на `Sub` процедурите, декларирани в модула.
    ///
    /// Ползва се за решаване на двусмислие в statement позиция:
    ///
    /// ```vb
    /// TryMoneyValue = True     ' израз (присвояване на резултата на Function)
    /// Inner                    ' извикване (Sub без аргументи)
    /// ```
    ///
    /// Без това и двете изглеждат като „голо име на собствен ред“ — и ако ги
    /// третираме винаги като извикване, `= True` се поглъща като аргумент.
    known_subs: std::collections::HashSet<String>,
    /// Имена (lowercase) на **реферираните** labels — целите на `GoTo` и
    /// `On Error GoTo`, събрани с lookahead от целия модул.
    ///
    /// Защо е нужно: `Ident ':'` в началото на statement е **двусмислено**.
    ///
    /// | Код | Значение |
    /// |---|---|
    /// | `Skip:` | label |
    /// | `a = 1: b = 2` | две присвоявания, разделени с `:` |
    ///
    /// Преди тази проверка ВСЕКИ `Ident ':'` ставаше label, значи
    /// `a = 1: b = 2` се разпадаше на `a` (label) + `= 1` (невалидно) —
    /// реален бъг, намерен при `docs/ai/builtins/files/`.
    ///
    /// Правилото: **label ⇔ името е реферирано от `GoTo` някъде в модула**.
    /// VBA изисква целта на `GoTo` да съществува, значи в реален код всяка
    /// истинска label е реферирана. Неизползвана label (`Dead:`) се приема
    /// като присвояване и кодът след нея на същия ред работи.
    labels: std::collections::HashSet<String>,
}

/// Събира имената (lowercase) на `Sub` процедурите в потока от токени.
///
/// Гледа за `[Public|Private|Friend] [Static] Sub <име>` в началото на ред
/// (или след `:`). Не се нуждаем от проследяване на дълбочина: `Sub <име>`
/// в началото на ред в VBA **винаги** е декларация (вложени Sub-ове няма).
///
/// Резултатът се ползва само за едно решение: голо име на собствен ред е
/// извикване ⇔ името е `Sub` (виж `parse_call_stmt`).
fn collect_sub_names(tokens: &[Token]) -> std::collections::HashSet<String> {
    let mut out = std::collections::HashSet::new();
    for i in 0..tokens.len() {
        // `Sub` трябва да е в началото на statement (след Newline или `:`),
        // за да не хванем `Exit Sub` / `End Sub`.
        let prev = if i == 0 { None } else { Some(&tokens[i - 1]) };
        let at_start = match prev {
            None => true,
            Some(Token::Newline) => true,
            Some(Token::Op(Op::Colon)) => true,
            // `Public Sub x` / `Private Sub x` / `Friend Sub x` / `Static Sub x`
            Some(Token::Keyword(Keyword::Public | Keyword::Private | Keyword::Static)) => true,
            _ => false,
        };
        if !at_start {
            continue;
        }
        if let Token::Keyword(Keyword::Sub) = tokens[i] {
            if let Some(Token::Ident(name)) = tokens.get(i + 1) {
                out.insert(name.to_lowercase());
            }
        }
    }
    out
}
/// Събира имената (lowercase) на **реферираните** labels в потока от токени.
///
/// Реферирани = цели на `GoTo <име>` и `On Error GoTo <име>`. `GoTo 0` се
/// пропуска (това е "изключи грешника", не label).
///
/// Използва се, за да различи `Skip:` (label) от `a = 1: b = 2` (две
/// присвоявания). Виж полето `Parser::labels`.
fn collect_goto_targets(tokens: &[Token]) -> std::collections::HashSet<String> {
    let mut out = std::collections::HashSet::new();
    for i in 0..tokens.len() {
        if let Token::Keyword(Keyword::GoTo) = tokens[i] {
            match tokens.get(i + 1) {
                // `GoTo <име>`
                Some(Token::Ident(name)) => {
                    out.insert(name.to_lowercase());
                }
                // `GoTo 0` — изключване на грешника, не е label.
                Some(Token::Int(_)) => {}
                _ => {}
            }
        }
    }
    out
}

/// Извлича името на Enum от константите, добавени след `before`.
///
/// `parse_enum_into` добавя `(member, v)` и `("Enum.member", v)` за всеки член.
/// Квалифицираният вид е `<Name>.<member>` — взимаме първата такава константа
/// и отрязваме след точката.
fn enum_name_from_consts(consts: &[(String, VbaValue)], before: usize) -> String {
    for (name, _) in consts.iter().skip(before) {
        if let Some(dot) = name.find('.') {
            return name[..dot].to_string();
        }
    }
    String::new()
}

/// Маркер за процедура, която носи module-level декларации.
/// `parse_module` я прехвърля в `Module.decls` и НЕ я регистрира като процедура.
pub const MODULE_FIELD_MARKER: &str = "__module_field__";

impl Parser {
    pub fn new(tokens: Vec<Token>) -> Self {
        Parser {
            tokens,
            pos: 0,
            known_subs: std::collections::HashSet::new(),
            labels: std::collections::HashSet::new(),
        }
    }

    pub fn parse_module(&mut self) -> VbaResult<Module> {
        let mut module = Module::default();
        self.skip_newlines();
        if self.at_eof() {
            return Ok(module);
        }

        // Първо събираме имената на всички `Sub` в модула — нужно е ЗАРАДИ
        // телата: `Inner` на собствен ред е извикване, а `TryMoneyValue` на
        // собствен ред е израз. Правим го с лек lookahead преди парсването.
        self.known_subs = collect_sub_names(&self.tokens);
        self.labels = collect_goto_targets(&self.tokens);

        // .cls header: `VERSION 1.0 CLASS`
        if self.is_kw(Keyword::Version) {
            self.bump(); // VERSION
                         // Skip version number and keywords until CLASS
            while !self.at_eof() && !self.is_kw(Keyword::Class) {
                self.bump();
            }
            if self.is_kw(Keyword::Class) {
                self.bump();
                module.is_class = true;
            }
            self.skip_newlines();
            // BEGIN ... END
            if self.is_kw(Keyword::Begin) {
                self.bump();
                while !self.at_eof() && !self.is_kw(Keyword::End) {
                    self.bump();
                }
                if self.is_kw(Keyword::End) {
                    self.bump();
                }
                self.skip_newlines();
            }
        }

        while !self.at_eof() {
            self.skip_newlines();
            if self.at_eof() {
                break;
            }
            // Текущ ред (1-based) за lint правилата.
            let cur_line = self.current_line();
            // `Attribute VB_Name = "..."`, `Option Explicit`, etc. — skip line
            if self.is_kw(Keyword::Attribute) || self.is_kw(Keyword::Option) {
                let is_attribute = self.is_kw(Keyword::Attribute);
                let is_option = self.is_kw(Keyword::Option);
                self.bump(); // консумираме Attribute / Option
                let mut line: Vec<Token> = Vec::new();
                while !matches!(self.peek(), Token::Newline | Token::Eof) {
                    line.push(self.bump());
                }
                if is_attribute {
                    // line: [Ident(VB_Name), Op(Eq), Str("clsUser")]
                    if let Some(name) = extract_vb_name(&line) {
                        module.class_name = Some(name);
                    }
                }
                if is_option {
                    // `Option Explicit` → флаг за lint (недекларирани променливи).
                    // ВАЖНО: `Explicit` е `Keyword::Explicit`, не `Ident`.
                    if matches!(line.first(), Some(Token::Keyword(Keyword::Explicit)))
                        || matches!(line.first(), Some(Token::Ident(w)) if w.eq_ignore_ascii_case("Explicit"))
                    {
                        module.has_option_explicit = true;
                    }
                }
                continue;
            }

            // `Type Foo ... End Type` — потребителски тип (UDT).
            // `Dim p As Foo` ще създава инстанция с тези полета.
            if self.is_kw(Keyword::Type) {
                module.type_enum_lines.push(cur_line);
                self.bump(); // Type
                let before = module.udts.len();
                self.parse_udt_into(&mut module, true)?;
                // `Type X` без модификатор е Public по подразбиране (lint L5).
                for udt in module.udts.iter().skip(before) {
                    module.udt_visibility.push((udt.name.clone(), true));
                }
                continue;
            }
            // `Enum Bar ... End Enum` — стойностите се регистрират като константи.
            if self.is_kw(Keyword::Enum) {
                module.type_enum_lines.push(cur_line);
                self.bump(); // Enum
                let before = module.consts.len();
                self.parse_enum_into(&mut module, true)?;
                // `Enum X` без модификатор = Public по подразбиране → L8.
                let name = enum_name_from_consts(&module.consts, before);
                module.enum_visibility.push((name, true));
                continue;
            }

            // `Public Type Foo ... End Type` / `Private Enum Bar ... End Enum`
            if (self.is_kw(Keyword::Public) || self.is_kw(Keyword::Private))
                && matches!(
                    self.peek2(),
                    Token::Keyword(Keyword::Type) | Token::Keyword(Keyword::Enum)
                )
            {
                module.type_enum_lines.push(cur_line);
                let is_public = self.is_kw(Keyword::Public);
                self.bump(); // Public/Private
                if self.is_kw(Keyword::Type) {
                    self.bump(); // Type
                    let before = module.udts.len();
                    self.parse_udt_into(&mut module, false)?;
                    // Запомняме видимостта на новия UDT (за lint L5).
                    for udt in module.udts.iter().skip(before) {
                        module.udt_visibility.push((udt.name.clone(), is_public));
                    }
                } else {
                    self.bump(); // Enum
                    let before = module.consts.len();
                    self.parse_enum_into(&mut module, false)?;
                    // L8: `Public Enum` в `.bas` → Excel виси при COM Run.
                    let name = enum_name_from_consts(&module.consts, before);
                    module.enum_visibility.push((name, is_public));
                }
                continue;
            }

            // `Dim x As Long` на module level (често в .cls)
            if self.is_kw(Keyword::Dim) {
                self.bump();
                let decls = self.parse_module_decls()?;
                // L1: редът на всяка декларация — за да хванем „декларация
                // след процедура" (Excel: `Only comments may appear after
                // End Sub`).
                for _ in 0..decls.len() {
                    module.decl_lines.push(cur_line);
                }
                module.decls.extend(decls);
                continue;
            }

            // `Public Const X As T = v` / `Private Const` на module level.
            //
            // Реален случай (реален проект, 6 файла):
            //   Public Const APP_VERSION As String = "1.1.0"
            //   Private Const DAYS_IN_WEEK As Long = 7
            //
            // Без това парсерът чакаше `Sub/Function/Property` след `Public`
            // и гърмеше с „очаквахме Sub/Function/Property, получихме Const".
            //
            // ⚠️ Ако след `Public`/`Private` идва `Sub`/`Function`/`Property`,
            // това НЕ е модулна променлива, а процедура — дори когато е СЛЕД
            // `End Sub`. Преди `parse_procedure` я поглъщаше като „module-level
            // поле" (`MODULE_FIELD_MARKER`) и декларацията изчезваше: линтерът
            // не можеше да я види (L1) и процедурата не се изпълняваше.
            // Разборът на параметрите гърми тогава с объркващо съобщение.
            let next_is_proc = matches!(
                self.peek2(),
                Token::Keyword(Keyword::Sub | Keyword::Function | Keyword::Property)
            );
            if !next_is_proc
                && (self.is_kw(Keyword::Public) || self.is_kw(Keyword::Private))
                && matches!(self.peek2(), Token::Keyword(Keyword::Const))
            {
                self.bump(); // Public/Private
                self.bump(); // Const
                let stmt = self.parse_const_decls()?;
                if let Stmt::Dim { decls } = stmt {
                    for _ in 0..decls.len() {
                        module.decl_lines.push(cur_line);
                    }
                    module.decls.extend(decls);
                }
                continue;
            }

            // `Const X = v` без модификатор на module level.
            if self.is_kw(Keyword::Const) {
                self.bump();
                let stmt = self.parse_const_decls()?;
                if let Stmt::Dim { decls } = stmt {
                    for _ in 0..decls.len() {
                        module.decl_lines.push(cur_line);
                    }
                    module.decls.extend(decls);
                }
                continue;
            }

            // Първа процедура → запомняме реда (lint L1).
            //
            // ВАЖНО: `had_proc` се снема ПРЕДИ присвояването. `parse_procedure`
            // може да върне `MODULE_FIELD_MARKER` (module-level `Private`/
            // `Public` променлива), което НЕ е процедура — иначе
            // `Private m_rates` на ред 32 в модул без процедури ставаше
            // „първа процедура" и всяка следваща декларация изглеждаше
            // „след процедура" (фалшив L1, хванато на практика).
            let had_proc = module.first_proc_line.is_some();
            if !had_proc {
                module.first_proc_line = Some(cur_line);
            }
            let def = self.parse_procedure()?;
            if def.name == MODULE_FIELD_MARKER {
                // Маркерът не е процедура → `0`, за да остане `proc_lines`
                // подравнен с `procedures`.
                module.proc_lines.push(0);
                // Module-level декларация → `module.decls`, не е процедура.
                // Редът се записва само ако вече има ИСТИНСКА процедура преди
                // нея — точно това, което Excel отказва (`Only comments may
                // appear after End Sub`).
                if had_proc {
                    for stmt in &def.body {
                        if let Stmt::Dim { decls } = stmt {
                            for _ in 0..decls.len() {
                                module.decl_lines.push(cur_line);
                            }
                        }
                    }
                } else {
                    // Не беше процедура → освобождаваме `first_proc_line`.
                    module.first_proc_line = None;
                }
                for stmt in def.body {
                    if let Stmt::Dim { decls } = stmt {
                        module.decls.extend(decls);
                    }
                }
            } else {
                module.proc_lines.push(cur_line);
                // Редът на декларацията — за lint L13 (`If Two(1) Then`).
                let mut def = def;
                def.line = cur_line;
                module.procedures.push(def);
            }
            self.skip_newlines();
        }
        Ok(module)
    }

    // -----------------------------------------------------------------
    // Helpers
    // -----------------------------------------------------------------

    fn peek(&self) -> &Token {
        self.tokens.get(self.pos).unwrap_or(&Token::Eof)
    }

    fn peek2(&self) -> &Token {
        self.tokens.get(self.pos + 1).unwrap_or(&Token::Eof)
    }

    fn bump(&mut self) -> Token {
        let t = self.peek().clone();
        self.pos += 1;
        t
    }

    fn at_eof(&self) -> bool {
        matches!(self.peek(), Token::Eof)
    }

    fn skip_newlines(&mut self) {
        while matches!(self.peek(), Token::Newline) {
            self.pos += 1;
        }
    }

    fn eat_newlines(&mut self) {
        self.skip_newlines();
    }

    fn expect_keyword(&mut self, kw: Keyword) -> VbaResult<()> {
        if matches!(self.peek(), Token::Keyword(k) if *k == kw) {
            self.pos += 1;
            Ok(())
        } else {
            Err(VbaError::parse_at(
                self.pos,
                format!("expected keyword {:?}, got {:?}", kw, self.peek()),
            ))
        }
    }

    fn expect_op(&mut self, op: Op) -> VbaResult<()> {
        if matches!(self.peek(), Token::Op(o) if *o == op) {
            self.pos += 1;
            Ok(())
        } else {
            Err(VbaError::parse_at(
                self.pos,
                format!(
                    "expected operator {:?}, got {:?} (pos {})",
                    op,
                    self.peek(),
                    self.pos
                ),
            ))
        }
    }

    fn expect_ident(&mut self) -> VbaResult<String> {
        if let Token::Ident(s) = self.peek().clone() {
            self.pos += 1;
            Ok(s)
        } else if let Token::Keyword(kw) = self.peek().clone() {
            // Контекстни ключови думи: VBA ги приема като имена там, където
            // ключова дума не може да стои (`Dim version As Long`).
            if is_contextual_keyword(kw) {
                self.pos += 1;
                Ok(keyword_as_name(kw).to_string())
            } else {
                Err(VbaError::parse_at(
                    self.pos,
                    format!(
                        "expected an identifier, got {:?} (reserved keyword - cannot be a name)",
                        self.peek()
                    ),
                ))
            }
        } else {
            Err(VbaError::parse_at(
                self.pos,
                format!("expected an identifier, got {:?}", self.peek()),
            ))
        }
    }

    /// Ако `e` е достъп до член (`obj.Prop`, `obj.method(...)` или
    /// квалифицирано име `obj.method` от `parse_postfix`), връща
    /// `(object, member)` — за `MemberAssign` (Property Let/Set).
    ///
    /// ⚠️ **Изхвърля аргументите** (`obj.Item(k)` → `(obj, "Item")`). Затова
    /// `d.Item(k) = v` губеше ключа. За пълен вариант виж `member_parts_args`.
    fn member_parts(e: Expr) -> Option<(Expr, String)> {
        match e {
            Expr::Member { target, member } => Some((*target, member)),
            Expr::MemberCall { target, member, .. } => Some((*target, member)),
            // `obj.method(...)` → `Expr::Call { name: "obj.method" }`
            Expr::Call { name, .. } => {
                let dot = name.rfind('.')?;
                let (obj, member) = (&name[..dot], &name[dot + 1..]);
                Some((Expr::Var(obj.to_string()), member.to_string()))
            }
            _ => None,
        }
    }

    /// `obj.member[(args)] = value` → `MemberAssign`.
    ///
    /// **Защо пази аргументите:** `d.Item("Key") = 9` трябва да пише под
    /// ключа, не свойство наречено `Item`. Когато има аргументи, ги слагаме
    /// в `object` като `MemberCall { target, member, args }` — интерпретаторът
    /// вижда точно това и разбира за кой ключ става дума
    /// (`Stmt::MemberAssign` → Dictionary-клонът).
    fn member_assign_from(obj: Expr, value: Expr) -> Option<Stmt> {
        let (object, member, args) = Self::member_parts_args(obj)?;
        let object = if args.is_empty() {
            object
        } else {
            Expr::MemberCall {
                target: Box::new(object),
                member: member.clone(),
                args,
            }
        };
        Some(Stmt::MemberAssign {
            object,
            member,
            value,
            is_set: false,
        })
    }

    /// Като `member_parts`, но **пази аргументите**.
    ///
    /// `obj.Item(k) = v` дава `(Var("obj"), "Item", [k])`. Без тях записът по
    /// ключ в Dictionary беше невъзможен: `d.Item("Key") = 9` ставаше
    /// `MemberAssign { member: "Item" }` и пишеше свойство наречено `Item`,
    /// вместо стойността под ключа. Виж `_FIXED.md`, бъг 60.
    fn member_parts_args(e: Expr) -> Option<(Expr, String, Vec<Expr>)> {
        match e {
            Expr::Member { target, member } => Some((*target, member, Vec::new())),
            Expr::MemberCall {
                target,
                member,
                args,
            } => Some((*target, member, args)),
            Expr::Call { name, args } => {
                let dot = name.rfind('.')?;
                let (obj, member) = (&name[..dot], &name[dot + 1..]);
                Some((Expr::Var(obj.to_string()), member.to_string(), args))
            }
            _ => None,
        }
    }

    /// Име на член на обект: `ws.Cells(...).Select` — `Select` е VBA keyword,
    /// но също и име на метод. Затова в member позиция (след `.`) приемаме и
    /// ключови думи като идентификатори.
    fn expect_member_name(&mut self) -> VbaResult<String> {
        match self.peek().clone() {
            Token::Ident(s) => {
                self.pos += 1;
                Ok(s)
            }
            Token::Keyword(kw) => {
                self.pos += 1;
                Ok(keyword_as_name(kw).to_string())
            }
            _ => Err(VbaError::parse_at(
                self.pos,
                format!(
                    "expected a member name, got {:?} (pos {})",
                    self.peek(),
                    self.pos
                ),
            )),
        }
    }

    fn maybe_keyword(&mut self, kw: Keyword) -> bool {
        if matches!(self.peek(), Token::Keyword(k) if *k == kw) {
            self.pos += 1;
            true
        } else {
            false
        }
    }

    fn maybe_op(&mut self, op: Op) -> bool {
        if matches!(self.peek(), Token::Op(o) if *o == op) {
            self.pos += 1;
            true
        } else {
            false
        }
    }

    fn is_kw(&self, kw: Keyword) -> bool {
        matches!(self.peek(), Token::Keyword(k) if *k == kw)
    }

    fn is_op(&self, op: Op) -> bool {
        matches!(self.peek(), Token::Op(o) if *o == op)
    }

    /// Пропуска `:` — разделител на statements в един ред (`Dim x: x = 1`).
    fn skip_colons(&mut self) {
        while self.maybe_op(Op::Colon) {}
    }

    /// Текущ ред в изходния код (1-based), изчислен от броя `Newline` токени
    /// до текущата позиция. Използва се от lint правилата.
    fn current_line(&self) -> usize {
        1 + self.tokens[..self.pos.min(self.tokens.len())]
            .iter()
            .filter(|t| matches!(t, Token::Newline))
            .count()
    }
}

impl Parser {
    fn parse_procedure(&mut self) -> VbaResult<ProcedureDef> {
        // Visibility prefix (по подразбиране Public). В клас може да е и преди
        // module-level Dim/Const (`Private mCount As Long`).
        let mut is_public = true;
        let mut saw_visibility = false;
        if self.maybe_keyword(Keyword::Private) {
            is_public = false;
            saw_visibility = true;
        } else if self.maybe_keyword(Keyword::Public) {
            is_public = true;
            saw_visibility = true;
        }
        self.maybe_keyword(Keyword::Static);

        // `Private mCount As Long` / `Dim mCount As Long` — module-level поле.
        // Връщаме процедура-маркер; `parse_module` прехвърля тялото ѝ в
        // `module.decls` (= полета на инстанцията, когато модулът е клас).
        if saw_visibility && matches!(self.peek(), Token::Ident(_)) {
            let decls = self.parse_module_decls()?;
            return Ok(ProcedureDef {
                name: MODULE_FIELD_MARKER.to_string(),
                params: vec![],
                has_param_array: false,
                param_defaults: vec![],
                param_byref: vec![],
                param_optional: vec![],
                kind: ProcedureKind::Sub,
                is_public,
                body: vec![Stmt::Dim { decls }],
                line: 0,
            });
        }

        let kind = if self.maybe_keyword(Keyword::Sub) {
            ProcedureKind::Sub
        } else if self.maybe_keyword(Keyword::Function) {
            ProcedureKind::Function
        } else if self.maybe_keyword(Keyword::Property) {
            if self.maybe_keyword(Keyword::Get) {
                ProcedureKind::PropertyGet
            } else if self.maybe_keyword(Keyword::Let) {
                ProcedureKind::PropertyLet
            } else if self.maybe_keyword(Keyword::Set) {
                ProcedureKind::PropertySet
            } else {
                return Err(VbaError::parse_at(
                    self.pos,
                    "Property must be followed by Get, Let or Set",
                ));
            }
        } else {
            return Err(VbaError::parse_at(
                self.pos,
                format!("expected Sub/Function/Property, got {:?}", self.peek()),
            ));
        };
        let name = self.expect_ident()?;

        // Параметри
        let mut params = Vec::new();
        let mut param_defaults: Vec<Option<Expr>> = Vec::new();
        // `true` = ByRef за съответния параметър (виж `ProcedureDef::param_byref`).
        let mut param_byref: Vec<bool> = Vec::new();
        // `true` = `Optional` за съответния параметър (виж
        // `ProcedureDef::param_optional`). Без него `Two 1` при
        // `Sub Two(a, b)` минаваше тихо — Excel дава `Argument not optional`.
        let mut param_optional: Vec<bool> = Vec::new();
        // `ParamArray` е флаг на процедурата, а не на параметъра: VBA събира
        // всички останали аргументи в един масив и го подава на последния
        // параметър. Затова тук само запомняме, че го има.
        let mut has_param_array = false;
        if self.maybe_op(Op::LParen) {
            if !self.maybe_op(Op::RParen) {
                loop {
                    // Модификатори в ПРОИЗВОЛЕН ред.
                    //
                    // VBA приема `Optional ByVal x` И `ByVal x` И `ByRef x`.
                    // Старият код ги проверяваше в фиксиран ред
                    // (ByVal → ByRef → Optional) и `Optional ByVal` гърмеше
                    // с „очаквахме идентификатор, получихме Keyword(ByVal)".
                    //
                    // Реален случай (реален проект):
                    //   Optional ByVal windowStartMinutes As Long = 0
                    //   Optional ByRef data As Variant
                    //
                    // `ByRef` е и подразбиращото се (без модификатор).
                    let mut byref = true;
                    let mut is_optional = false;
                    loop {
                        if self.maybe_keyword(Keyword::ByVal) {
                            byref = false;
                            continue;
                        }
                        if self.maybe_keyword(Keyword::ByRef) {
                            byref = true;
                            continue;
                        }
                        if self.maybe_keyword(Keyword::Optional) {
                            is_optional = true;
                            continue;
                        }
                        if self.maybe_keyword(Keyword::ParamArray) {
                            has_param_array = true;
                            continue;
                        }
                        break;
                    }
                    let pname = self.expect_ident()?;
                    params.push(pname);
                    param_byref.push(byref);
                    param_optional.push(is_optional);

                    // `ByRef arr() As Long` — масив като параметър.
                    if self.maybe_op(Op::LParen) {
                        self.expect_op(Op::RParen)?;
                    }
                    if self.maybe_keyword(Keyword::As) {
                        if let Token::Ident(_) = self.peek() {
                            self.pos += 1;
                        }
                        // Квалифициран тип: `As MSForms.ReturnBoolean`,
                        // `As Excel.Range`, `As VBA.Collection`.
                        while self.is_op(Op::Dot) {
                            self.bump();
                            if matches!(self.peek(), Token::Ident(_) | Token::Keyword(_)) {
                                self.bump();
                            }
                        }
                    }
                    // `Optional status As String = ""` — default стойност.
                    // ВАЖНО: пазим я (не я изхвърляме) — иначе `Greet("Ada")`
                    // подава `Empty` и резултатът е `", Ada"` вместо
                    // `"Hello, Ada"`.
                    let default = if self.maybe_op(Op::Eq) {
                        Some(self.parse_expr()?)
                    } else {
                        None
                    };
                    param_defaults.push(default);
                    if !self.maybe_op(Op::Comma) {
                        break;
                    }
                }
                self.expect_op(Op::RParen)?;
            }
        }
        // Return type на Function: `) As Long`
        if self.maybe_keyword(Keyword::As) {
            if let Token::Ident(_) = self.peek() {
                self.pos += 1;
            }
        }
        self.eat_newlines();

        // Тяло — докато срещнем `End Sub`/`End Function`/`End Property`
        let mut body = Vec::new();
        loop {
            self.skip_newlines();
            if self.at_eof() {
                return Err(VbaError::parse_at(
                    self.pos,
                    "missing End Sub/End Function/End Property",
                ));
            }
            if self.is_kw(Keyword::End) {
                match self.peek2() {
                    Token::Keyword(Keyword::Sub)
                    | Token::Keyword(Keyword::Function)
                    | Token::Keyword(Keyword::Property) => {
                        self.pos += 1; // End
                        self.pos += 1; // Sub/Function/Property
                        break;
                    }
                    _ => {}
                }
            }
            let stmt = self.parse_stmt()?;
            body.push(stmt);
            // `Dim x As Long: x = 1` — двоеточието разделя statements на един ред.
            self.skip_colons();
        }
        Ok(ProcedureDef {
            name,
            params,
            has_param_array,
            param_defaults,
            param_byref,
            param_optional,
            kind,
            is_public,
            body,
            // Редът се слага от `parse_module` (там се знае първият ред на
            // декларацията). `0` = неизвестен.
            line: 0,
        })
    }

    /// Парсва тялото на `Type <име> ... End Type` (след `Type`).
    ///
    /// Формат на поле: `x As Long`, `name As String * 20` (fixed-length string —
    /// `* 20` се игнорира), `arr(1 To 5) As Long`, `inner As OtherUdt`.
    fn parse_udt_into(&mut self, module: &mut Module, allow_public: bool) -> VbaResult<()> {
        let _ = allow_public;
        let name = self.expect_ident()?;
        let mut fields: Vec<Decl> = Vec::new();
        loop {
            self.skip_newlines();
            self.skip_colons();
            if self.at_eof() {
                return Err(VbaError::parse_at(
                    self.pos,
                    format!("Type {}: unexpected end of file (missing End Type)", name),
                ));
            }
            if self.is_kw(Keyword::End) {
                self.bump(); // End
                if self.is_kw(Keyword::Type) {
                    self.bump();
                }
                break;
            }
            self.maybe_keyword(Keyword::Public);
            self.maybe_keyword(Keyword::Private);
            let fname = match self.peek().clone() {
                Token::Ident(s) => {
                    self.bump();
                    s
                }
                // Поле, което е VBA ключова дума (напр. `Date`) — позволяваме.
                Token::Keyword(k) => {
                    self.bump();
                    keyword_as_name(k).to_string()
                }
                other => {
                    return Err(VbaError::parse_at(
                        self.pos,
                        format!(
                            "Type {}: expected a field name, got {:?} (pos {})",
                            name, other, self.pos
                        ),
                    ))
                }
            };
            let mut bounds = None;
            let mut dynamic = false;
            if self.maybe_op(Op::LParen) {
                if self.maybe_op(Op::RParen) {
                    dynamic = true;
                } else {
                    let mut dims = Vec::new();
                    loop {
                        dims.push(self.parse_bound()?);
                        if !self.maybe_op(Op::Comma) {
                            break;
                        }
                    }
                    self.expect_op(Op::RParen)?;
                    bounds = Some(dims);
                }
            }
            let mut type_name = None;
            if self.maybe_keyword(Keyword::As) {
                if self.is_kw(Keyword::New) {
                    self.bump();
                }
                if let Token::Ident(t) = self.peek().clone() {
                    type_name = Some(t);
                    self.pos += 1;
                }
                // `As String * 20` — fixed-length string, `* 20` се изхвърля.
                if self.is_op(Op::Star) {
                    self.bump(); // *
                    if matches!(self.peek(), Token::Int(_)) {
                        self.bump();
                    }
                }
            }
            fields.push(Decl {
                name: fname,
                type_name,
                bounds,
                dynamic,
                init: None,
                as_new: false,
            });
            self.skip_to_newline();
        }
        module.udts.push(UdtDef { name, fields });
        Ok(())
    }

    /// Парсва тялото на `Enum <име> ... End Enum` (след `Enum`).
    ///
    /// Регистрира стойностите в `Module.consts`, за да работи `Color.Red`
    /// и `Red` директно.
    ///
    /// Поддържа:
    /// - auto-increment (`Red`, `Green` → 0, 1);
    /// - явни числа (`Blue = 10`, `Active = -1`);
    /// - **изрази** (`A = 1 + 2`, `Y = Base.X + 1`) — изчисляват се веднага,
    ///   защото зависят от вече дефинирани членове;
    /// - няколко члена на един ред (`A = 1, B = 2`).
    fn parse_enum_into(&mut self, module: &mut Module, allow_public: bool) -> VbaResult<()> {
        let _ = allow_public;
        let name = self.expect_ident()?;
        let mut next_val: i64 = 0;
        loop {
            self.skip_newlines();
            if self.at_eof() {
                return Err(VbaError::parse_at(
                    self.pos,
                    format!("Enum {}: unexpected end of file (missing End Enum)", name),
                ));
            }
            if self.is_kw(Keyword::End) {
                self.bump(); // End
                if self.is_kw(Keyword::Enum) {
                    self.bump();
                }
                break;
            }
            // `,` между членове на един ред — просто разделител.
            if self.maybe_op(Op::Comma) {
                continue;
            }
            let member = match self.peek().clone() {
                Token::Ident(s) => {
                    self.bump();
                    s
                }
                Token::Keyword(k) => {
                    self.bump();
                    keyword_as_name(k).to_string()
                }
                _ => {
                    self.skip_to_newline();
                    continue;
                }
            };
            let value = if self.maybe_op(Op::Eq) {
                // Израз: число, отрицателно число, `Base.X + 1`, `1 + 2` …
                // Изчислява се веднага (константите вече са регистрирани).
                match self.try_eval_enum_const_expr(module) {
                    Some(v) => v,
                    None => next_val,
                }
            } else {
                next_val
            };
            next_val = value + 1;
            module.consts.push((member.clone(), VbaValue::Int(value)));
            module
                .consts
                .push((format!("{}.{}", name, member), VbaValue::Int(value)));
            // Членовете свършват на `,` (следващ член) или на нов ред.
            if !self.maybe_op(Op::Comma) {
                self.skip_to_newline();
            }
        }
        Ok(())
    }

    /// Опитва да изчисли константен израз за Enum стойност.
    ///
    /// `None`, ако изразът не е константен (тогава викащият ползва
    /// auto-increment). Поддържа `Base.X` (друг Enum), числа и `+ - * / \ Mod`.
    fn try_eval_enum_const_expr(&mut self, module: &Module) -> Option<i64> {
        // Събираме токените до `,` или край на реда и ги смятаме.
        let start = self.pos;
        let mut depth = 0i32;
        while !self.at_eof() {
            match self.peek() {
                Token::Newline => break,
                Token::Op(Op::Comma) if depth == 0 => break,
                Token::Op(Op::LParen) => {
                    depth += 1;
                    self.bump();
                }
                Token::Op(Op::RParen) => {
                    if depth == 0 {
                        break;
                    }
                    depth -= 1;
                    self.bump();
                }
                _ => {
                    self.bump();
                }
            };
        }
        let end = self.pos;
        let toks = &self.tokens[start..end];
        eval_enum_tokens(toks, module)
    }

    /// Пропуска до края на реда.
    fn skip_to_newline(&mut self) {
        while !matches!(self.peek(), Token::Newline | Token::Eof) {
            self.bump();
        }
    }

    /// Парсва module-level декларация без водещо `Dim`/`Private` (вече сме
    /// консумирали `Private`/`Public`). Поддържа `mCount As Long`,
    /// `mCount`, `a(1 To 5)`, `c As New Collection`, списък със запетаи.
    fn parse_module_decls(&mut self) -> VbaResult<Vec<Decl>> {
        let mut decls = Vec::new();
        loop {
            let name = self.expect_ident()?;
            let mut bounds = None;
            let mut dynamic = false;
            if self.maybe_op(Op::LParen) {
                if self.maybe_op(Op::RParen) {
                    dynamic = true;
                } else {
                    let mut dims = Vec::new();
                    loop {
                        dims.push(self.parse_bound()?);
                        if !self.maybe_op(Op::Comma) {
                            break;
                        }
                    }
                    self.expect_op(Op::RParen)?;
                    bounds = Some(dims);
                }
            }
            let mut type_name = None;
            if self.maybe_keyword(Keyword::As) {
                // `As New clsFoo` — типът е името на класа, но е „New“
                if self.is_kw(Keyword::New) {
                    self.bump();
                }
                if let Token::Ident(t) = self.peek().clone() {
                    type_name = Some(t);
                    self.pos += 1;
                }
            }
            decls.push(Decl {
                name,
                type_name,
                bounds,
                dynamic,
                init: None,
                // Module-level `Private m As New Cls` — поддържаме синтаксиса;
                // lazy-инициализацията е само за процедурни `Dim` (виж
                // `Stmt::Dim` + `Interp::autonew`).
                as_new: false,
            });
            if !self.maybe_op(Op::Comma) {
                break;
            }
        }
        // Консумираме края на реда.
        while !matches!(self.peek(), Token::Newline | Token::Eof) {
            self.bump();
        }
        Ok(decls)
    }

    // -----------------------------------------------------------------
    // Statements
    // -----------------------------------------------------------------

    /// Празна ли е позицията на аргумента (`Foo a, , c`, `Foo a,`)?
    fn arg_position_is_blank(tok: &Token) -> bool {
        matches!(tok, Token::Newline | Token::Eof)
            || matches!(
                tok,
                Token::Op(Op::Comma) | Token::Op(Op::RParen) | Token::Op(Op::ColonEq)
            )
    }

    /// Аргумент на извикване: израз, `name:=expr` или **празна позиция**.
    ///
    /// Празната позиция (`Foo a, , b` — реално в `Err.Raise 5, , "msg"`) става
    /// `Expr::Empty` и **се запазва на мястото си**, а не се изхвърля. Преди
    /// `Foo a, , b` даваше само 2 аргумента, значи `b` получаваше позицията на
    /// втория параметър (тихо грешно) и lint L13 не можеше да различи
    /// „пропуснат в средата" от „липсва в края".
    ///
    /// ⚠️ **Изрично написаното `Empty` НЕ е празна позиция** — то е подадена
    /// стойност и се маркира като `Expr::ExplicitEmpty` (T212 R22).
    fn parse_call_arg_here(&mut self) -> VbaResult<Expr> {
        // `Empty` е литерал (`parse_primary`), не празна позиция — но само
        // когато е написано изрично. Празната позиция се разпознава ПРЕДИ
        // израза, по текущия токен.
        if Self::arg_position_is_blank(self.peek()) {
            return Ok(Expr::Empty);
        }
        let e = self.parse_expr()?;
        Ok(match e {
            Expr::Empty => Expr::ExplicitEmpty,
            other => other,
        })
    }

    fn parse_stmt(&mut self) -> VbaResult<Stmt> {
        self.skip_newlines();
        match self.peek().clone() {
            Token::Keyword(Keyword::Dim) => self.parse_dim(),
            // `Const X As Long = 1` — константа; стойността се изчислява веднага
            Token::Keyword(Keyword::Const) => {
                self.bump();
                self.parse_const_decls()
            }
            Token::Keyword(Keyword::Let) => {
                self.bump();
                self.parse_set_like(false)
            }
            Token::Keyword(Keyword::Set) => {
                self.bump();
                self.parse_set_like(true)
            }
            Token::Keyword(Keyword::If) => self.parse_if(),
            Token::Keyword(Keyword::For) => self.parse_for_or_foreach(),
            Token::Keyword(Keyword::ReDim) => self.parse_redim(),
            Token::Keyword(Keyword::Erase) => self.parse_erase(),
            Token::Keyword(Keyword::Do) => self.parse_do(),
            Token::Keyword(Keyword::While) => self.parse_while(),
            Token::Keyword(Keyword::Select) => self.parse_select(),
            Token::Keyword(Keyword::Exit) => self.parse_exit(),
            Token::Keyword(Keyword::Debug) => self.parse_debug_print(),
            Token::Keyword(Keyword::With) => self.parse_with(),
            Token::Keyword(Keyword::On) => self.parse_on_error(),
            Token::Keyword(Keyword::Resume) => self.parse_resume(),
            // ------------------------------------------------------------------
            // Файлов I/O (VBA ядро). Семантиката е измерена в реален Excel.
            // ------------------------------------------------------------------
            Token::Keyword(Keyword::Open) => self.parse_open(),
            Token::Keyword(Keyword::Close) => self.parse_close_files(),
            // `Print #f, ...` — само когато СЛЕД `Print` има `#`.
            // (Гол `Print`, без `Debug.`, VBA също приема — но рядко се ползва.)
            Token::Keyword(Keyword::Print) => self.parse_print_file(),
            Token::Keyword(Keyword::Write) => self.parse_write_file(),
            Token::Keyword(Keyword::Input) => self.parse_input_file(),
            Token::Keyword(Keyword::Seek) => self.parse_seek_file(),
            Token::Keyword(Keyword::Lock) | Token::Keyword(Keyword::Unlock) => {
                // `Lock #n` / `Unlock #n` — MVP: парсваме и игнорираме.
                self.bump();
                self.skip_to_newline();
                Ok(Stmt::Nop)
            }
            // `Get #n, ...` / `Put #n, ...` — само при `#` след ключовата дума.
            // Иначе `Get` е начало на `Property Get`, а `Put` не е ключова.
            Token::Keyword(Keyword::Get) if matches!(self.peek2(), Token::Op(Op::Hash)) => {
                self.parse_get_file()
            }
            Token::Ident(w)
                if w.eq_ignore_ascii_case("put") && matches!(self.peek2(), Token::Op(Op::Hash)) =>
            {
                self.parse_put_file()
            }
            // `Line Input #n, s` — `Line` НЕ е ключова дума, затова е Ident.
            Token::Ident(w)
                if w.eq_ignore_ascii_case("line") && self.ident_at_is(self.pos + 1, "input") =>
            {
                self.parse_line_input_file()
            }
            // `GoTo <label>` — безусловен скок (без `On Error`).
            Token::Keyword(Keyword::GoTo) => {
                self.bump();
                let label = self.expect_ident()?;
                Ok(Stmt::GoTo { label })
            }
            // `.name = value` или `.Method args` — With-relative
            Token::Op(Op::Dot) => self.parse_with_relative(),
            // `[A1].Activate` / `[A1] = 5` — bracket нотация в statement позиция.
            Token::Op(Op::LBracket) => self.parse_ident_stmt_from_expr(),
            // `Me.Method args` / `Me.Prop = 1` в statement позиция.
            Token::Keyword(Keyword::Me) => self.parse_ident_stmt_from_expr(),
            // `:` — разделител на statements (`Dim x As Long: x = 1`)
            Token::Op(Op::Colon) => {
                self.bump();
                Ok(Stmt::Nop)
            }
            Token::Keyword(Keyword::Call) => {
                self.bump();
                self.parse_call_stmt()
            }
            Token::Ident(_) => self.parse_ident_stmt(),
            // Контекстни ключови думи като име на променлива:
            // `version = FileVersion()` (modSchema.bas:31).
            Token::Keyword(kw) if is_contextual_keyword(kw) => {
                if matches!(self.peek2(), Token::Op(Op::Eq)) {
                    let line = self.current_line();
                    let target = self.expect_ident()?;
                    self.bump(); // =
                    let value = self.parse_expr()?;
                    Ok(Stmt::Assign {
                        target,
                        value,
                        line,
                    })
                } else {
                    self.parse_ident_stmt()
                }
            }
            _ => Err(VbaError::parse_at(
                self.pos,
                format!(
                    "unexpected token in statement: {:?} (pos {})",
                    self.peek(),
                    self.pos
                ),
            )),
        }
    }

    /// `Dim x As Long, y As String`
    fn parse_dim(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::Dim)?;
        let mut decls = Vec::new();
        loop {
            let name = self.expect_ident()?;
            // `Dim a(1 To 10)` / `Dim a(10)` / `Dim a()` (динамичен)
            let mut bounds = None;
            let mut dynamic = false;
            if self.maybe_op(Op::LParen) {
                if self.maybe_op(Op::RParen) {
                    dynamic = true;
                } else {
                    let mut dims = Vec::new();
                    loop {
                        dims.push(self.parse_bound()?);
                        if !self.maybe_op(Op::Comma) {
                            break;
                        }
                    }
                    self.expect_op(Op::RParen)?;
                    bounds = Some(dims);
                }
            }
            let mut type_name = None;
            // `Dim x As New <Клас>` — **ПЪРВО** `New`, иначе `New` е ключова
            // дума и `type_name` остава `None` (значи `Dim c As New CostBook`
            // се третираше като Variant и `c.Lot` гърмеше). VBA създава
            // инстанцията **при първото ползване** (lazy), затова
            // `Decl::as_new` е флаг, а не `init: New...`.
            let mut as_new = false;
            if self.maybe_keyword(Keyword::As) {
                if self.maybe_keyword(Keyword::New) {
                    as_new = true;
                }
                if let Token::Ident(t) = self.peek().clone() {
                    type_name = Some(t);
                    self.pos += 1;
                }
            }
            decls.push(Decl {
                name,
                type_name,
                bounds,
                dynamic,
                init: None,
                as_new,
            });
            if !self.maybe_op(Op::Comma) {
                break;
            }
        }
        Ok(Stmt::Dim { decls })
    }

    // -----------------------------------------------------------------------
    // Помощни за файлов I/O
    // -----------------------------------------------------------------------

    /// Дали токенът на позиция `i` е ident `name` (case-insensitive) **или**
    /// ключовата дума `Input`. Използва се за `Line Input` (Input е ключова
    /// дума след v9, но исторически е била Ident).
    fn ident_at_is(&self, i: usize, name: &str) -> bool {
        match self.tokens.get(i) {
            Some(Token::Ident(s)) => s.eq_ignore_ascii_case(name),
            Some(Token::Keyword(Keyword::Input)) => name.eq_ignore_ascii_case("input"),
            _ => false,
        }
    }

    /// `#n` — връща **израза** след решетката.
    /// `#f` → `Var("f")`, `#1` → `Int(1)`.
    fn parse_file_number(&mut self) -> VbaResult<Expr> {
        self.expect_op(Op::Hash)?;
        match self.peek().clone() {
            Token::Int(_) | Token::Float(_) => self.parse_primary(),
            Token::Ident(_) => {
                let name = self.expect_ident()?;
                Ok(Expr::Var(name))
            }
            other => Err(VbaError::parse_at(
                self.pos,
                format!("expected a file number after `#`, got {:?}", other),
            )),
        }
    }

    /// `Open path For <mode> As #n`
    fn parse_open(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::Open)?;
        let path = self.parse_expr()?;
        if !self.maybe_keyword(Keyword::For) {
            return Err(VbaError::parse_at(
                self.pos,
                "Open: expected `For Input/Output/Append/Binary/Random`",
            ));
        }
        let mode = if self.maybe_keyword(Keyword::Input) {
            OpenMode::Input
        } else if self.maybe_keyword(Keyword::Append) {
            OpenMode::Append
        } else if self.maybe_keyword(Keyword::Binary) {
            OpenMode::Binary
        } else if let Token::Ident(w) = self.peek().clone() {
            if w.eq_ignore_ascii_case("output") {
                self.bump();
                OpenMode::Output
            } else if w.eq_ignore_ascii_case("random") {
                self.bump();
                OpenMode::Random
            } else {
                return Err(VbaError::parse_at(
                    self.pos,
                    format!("Open: unknown mode `{}`", w),
                ));
            }
        } else {
            return Err(VbaError::parse_at(self.pos, "Open: expected a mode"));
        };
        if !self.maybe_keyword(Keyword::As) {
            return Err(VbaError::parse_at(self.pos, "Open: expected `As #n`"));
        }
        let file_num = self.parse_file_number()?;
        self.skip_to_newline();
        Ok(Stmt::Open {
            path,
            mode,
            file_num,
        })
    }

    /// `Close #n` / `Close` (всички).
    fn parse_close_files(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::Close)?;
        if matches!(self.peek(), Token::Newline | Token::Eof) {
            return Ok(Stmt::CloseFiles { file_num: None });
        }
        let num = self.parse_file_number()?;
        self.skip_to_newline();
        Ok(Stmt::CloseFiles {
            file_num: Some(num),
        })
    }

    /// `Print #n, a; b` — `;` залепва.
    ///
    /// **Измерено в Excel:** `Print #f, a, b` (запетая между аргументите) е
    /// **COMPILE ERROR**, а `Print #f` без аргументи също.
    fn parse_print_file(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::Print)?;
        let file_num = self.parse_file_number()?;
        self.expect_op(Op::Comma)?;
        let mut parts = Vec::new();
        let mut trailing = PrintSep::Newline;
        loop {
            if matches!(self.peek(), Token::Newline | Token::Eof) {
                break;
            }
            if self.maybe_op(Op::Semi) {
                trailing = PrintSep::Semicolon;
                continue;
            }
            if self.is_op(Op::Comma) {
                return Err(VbaError::parse_at(
                    self.pos,
                    "Print #: a comma between arguments is a COMPILE ERROR in Excel \
                     (measured). Use `;`.",
                ));
            }
            trailing = PrintSep::Newline;
            parts.push(self.parse_expr()?);
        }
        if parts.is_empty() {
            return Err(VbaError::parse_at(
                self.pos,
                "Print #: no arguments is a COMPILE ERROR in Excel (measured). \
                 Use `Print #f, \"\"` for an empty line.",
            ));
        }
        Ok(Stmt::PrintFile {
            file_num,
            parts,
            trailing,
        })
    }

    /// `Write #n, a; b` — CSV с кавички, ВИНАГИ CRLF.
    fn parse_write_file(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::Write)?;
        let file_num = self.parse_file_number()?;
        self.expect_op(Op::Comma)?;
        let mut parts = Vec::new();
        loop {
            if matches!(self.peek(), Token::Newline | Token::Eof) {
                break;
            }
            if self.maybe_op(Op::Semi) || self.maybe_op(Op::Comma) {
                continue;
            }
            parts.push(self.parse_expr()?);
        }
        Ok(Stmt::WriteFile { file_num, parts })
    }

    /// `Input #n, a, b` — чете CSV стойности с типизация.
    fn parse_input_file(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::Input)?;
        if !matches!(self.peek(), Token::Op(Op::Hash)) {
            return Err(VbaError::parse_at(
                self.pos,
                "Input: expected `#n` (File Input). For the `Input(...)` function \
                 use it as an expression.",
            ));
        }
        let file_num = self.parse_file_number()?;
        self.expect_op(Op::Comma)?;
        let mut targets = Vec::new();
        loop {
            if matches!(self.peek(), Token::Newline | Token::Eof) {
                break;
            }
            if self.maybe_op(Op::Comma) {
                continue;
            }
            targets.push(self.expect_ident()?);
        }
        Ok(Stmt::InputFile { file_num, targets })
    }

    /// `Line Input #n, s` — `Line` е Ident (не ключова дума).
    fn parse_line_input_file(&mut self) -> VbaResult<Stmt> {
        self.bump(); // `line`
        match self.peek().clone() {
            Token::Keyword(Keyword::Input) | Token::Ident(_) => {
                self.bump();
            }
            _ => {
                return Err(VbaError::parse_at(
                    self.pos,
                    "expected `Input` after `Line`",
                ))
            }
        }
        let file_num = self.parse_file_number()?;
        self.expect_op(Op::Comma)?;
        let target = self.expect_ident()?;
        Ok(Stmt::LineInputFile { file_num, target })
    }

    /// `Seek #n, pos`
    fn parse_seek_file(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::Seek)?;
        let file_num = self.parse_file_number()?;
        self.expect_op(Op::Comma)?;
        let pos = self.parse_expr()?;
        Ok(Stmt::SeekFile { file_num, pos })
    }

    /// `Get #n, [pos], var` — клонът се задейства само при `#` след `Get`.
    fn parse_get_file(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::Get)?;
        let file_num = self.parse_file_number()?;
        self.expect_op(Op::Comma)?;
        let pos = if self.maybe_op(Op::Comma) {
            None
        } else {
            let p = self.parse_expr()?;
            self.expect_op(Op::Comma)?;
            Some(p)
        };
        let target = self.expect_ident()?;
        Ok(Stmt::GetFile {
            file_num,
            pos,
            target,
        })
    }

    /// `Put #n, [pos], value` — `Put` е Ident, клонът иска `#` след него.
    fn parse_put_file(&mut self) -> VbaResult<Stmt> {
        self.bump(); // `put`
        let file_num = self.parse_file_number()?;
        self.expect_op(Op::Comma)?;
        let pos = if self.maybe_op(Op::Comma) {
            None
        } else {
            let p = self.parse_expr()?;
            self.expect_op(Op::Comma)?;
            Some(p)
        };
        let value = self.parse_expr()?;
        Ok(Stmt::PutFile {
            file_num,
            pos,
            value,
        })
    }

    fn parse_const_decls(&mut self) -> VbaResult<Stmt> {
        let mut decls = Vec::new();
        loop {
            let name = self.expect_ident()?;
            let mut bounds = None;
            let mut dynamic = false;
            if self.maybe_op(Op::LParen) {
                if self.maybe_op(Op::RParen) {
                    dynamic = true;
                } else {
                    let mut dims = Vec::new();
                    loop {
                        dims.push(self.parse_bound()?);
                        if !self.maybe_op(Op::Comma) {
                            break;
                        }
                    }
                    self.expect_op(Op::RParen)?;
                    bounds = Some(dims);
                }
            }
            let mut type_name = None;
            if self.maybe_keyword(Keyword::As) {
                if let Token::Ident(t) = self.peek().clone() {
                    type_name = Some(t);
                    self.pos += 1;
                }
            }
            let mut init = None;
            if self.maybe_op(Op::Eq) {
                init = Some(self.parse_expr()?);
            }
            decls.push(Decl {
                name,
                type_name,
                bounds,
                dynamic,
                init,
                // `Static x As ...` / `Const` — `As New` не се поддържа тук.
                as_new: false,
            });
            if !self.maybe_op(Op::Comma) {
                break;
            }
        }
        Ok(Stmt::Dim { decls })
    }

    /// `Set x = v` / `Let x = v`, включително `Set obj.Prop = v` / `Let obj.Prop = v`.
    /// `Me.Prop = v` също (Me е ключова дума).
    fn parse_set_like(&mut self, is_set: bool) -> VbaResult<Stmt> {
        // `Me.Prop = v`
        if self.is_kw(Keyword::Me) {
            self.bump();
            self.expect_op(Op::Dot)?;
            let member = self.expect_ident()?;
            self.expect_op(Op::Eq)?;
            let value = self.parse_expr()?;
            return Ok(Stmt::MemberAssign {
                object: Expr::Me,
                member,
                value,
                is_set,
            });
        }
        let target = self.expect_ident()?;
        // `Set obj(k) = v` / `Let obj(k) = v` — индексиран target.
        //
        // ВАЖНО: `Set d(key) = obj` НЕ е `d = d(key)` — за Dictionary това е
        // `d.Item(key) = obj` (запис). Затова НЕ може да мине през `parse_expr`
        // (той прави `Expr::Index`) и да се надяваме на `Stmt::Set`.
        //
        // Среща се в реалния проект (modAppointments.bas):
        //     Set result(modRoutes.RESULT_DATA) = info
        //     result(modRoutes.RESULT_MESSAGE) = problemText
        if self.is_op(Op::LParen) {
            self.bump();
            let mut index = Vec::new();
            if !self.maybe_op(Op::RParen) {
                loop {
                    index.push(self.parse_expr()?);
                    if !self.maybe_op(Op::Comma) {
                        break;
                    }
                }
                self.expect_op(Op::RParen)?;
            }
            // Цепочка след първия индекс: `Set d(k)(k2) = v` / `Set d(k).Prop = v`.
            //
            // ВАЖНО: `Set d("inner")("id") = obj` е валиден VBA — вложено
            // индексиране при ЗАПИС. Затова след първия `(…)` пускаме
            // `postfix_from`, за да се веригират останалите постфикси
            // (`(…)` и `.member`), и после търсим `=`.
            let base = Expr::Index {
                target: Box::new(Expr::Var(target.clone())),
                index: index.clone(),
            };
            if self.is_op(Op::LParen) || self.is_op(Op::Dot) {
                let target_expr = self.postfix_from(base)?;
                if self.maybe_op(Op::Dot) {
                    let member = self.expect_member_name()?;
                    self.expect_op(Op::Eq)?;
                    let value = self.parse_expr()?;
                    return Ok(Stmt::MemberAssign {
                        object: target_expr,
                        member,
                        value,
                        is_set,
                    });
                }
                self.expect_op(Op::Eq)?;
                let value = self.parse_expr()?;
                return Ok(Stmt::IndexTargetAssign {
                    target: target_expr,
                    value,
                    is_set,
                });
            }
            self.expect_op(Op::Eq)?;
            let value = self.parse_expr()?;
            return Ok(Stmt::SetIndexAssign {
                target,
                index,
                value,
                is_set,
            });
        }
        // `obj.Prop = v` и `obj.Item(k) = v`
        if self.maybe_op(Op::Dot) {
            let member = self.expect_ident()?;
            // ⚠️ `d.Item(k) = v` — Dictionary запис по ключ. Без това
            // `expect_op(Eq)` гърмеше на `(` и парсерът падаше към път, който
            // ИЗХВЪРЛЯ аргументите → `MemberAssign { member: "Item" }`, т.е.
            // пишеше се свойство наречено `Item` (тих no-op).
            // Виж `_FIXED.md`, бъг 60.
            if self.is_op(Op::LParen) {
                self.bump();
                let mut args = Vec::new();
                if !self.maybe_op(Op::RParen) {
                    loop {
                        args.push(self.parse_call_arg_here()?);
                        if !self.maybe_op(Op::Comma) {
                            break;
                        }
                    }
                    self.expect_op(Op::RParen)?;
                }
                self.expect_op(Op::Eq)?;
                let value = self.parse_expr()?;
                return Ok(Stmt::MemberAssign {
                    object: Expr::MemberCall {
                        target: Box::new(Expr::Var(target)),
                        member: member.clone(),
                        args,
                    },
                    member,
                    value,
                    is_set,
                });
            }
            self.expect_op(Op::Eq)?;
            let value = self.parse_expr()?;
            return Ok(Stmt::MemberAssign {
                object: Expr::Var(target),
                member,
                value,
                is_set,
            });
        }
        self.expect_op(Op::Eq)?;
        let value = self.parse_expr()?;
        if is_set {
            Ok(Stmt::Set { target, value })
        } else {
            Ok(Stmt::Let { target, value })
        }
    }

    fn parse_ident_stmt(&mut self) -> VbaResult<Stmt> {
        // `Label:` — идентификатор, последван от ':', **но само ако е цел на
        // `GoTo`** (виж `Parser::labels`). Иначе `a = 1: b = 2` се разпада на
        // `a` (label) + `= 1` — реален бъг, намерен при файловата група.
        if matches!(self.peek2(), Token::Op(Op::Colon)) {
            if let Token::Ident(name) = self.peek() {
                if self.labels.contains(&name.to_lowercase()) {
                    let name = name.clone();
                    self.bump(); // име
                    self.bump(); // :
                    return Ok(Stmt::Label { name });
                }
            }
        }
        if matches!(self.peek2(), Token::Op(Op::Eq)) {
            let line = self.current_line();
            let target = self.expect_ident()?;
            self.bump();
            let value = self.parse_expr()?;
            return Ok(Stmt::Assign {
                target,
                value,
                line,
            });
        }
        // `arr(i) = x` / `arr(i, j) = x` — IndexAssign
        if matches!(self.peek2(), Token::Op(Op::LParen)) {
            // Възможно е да е `arr(...) = x` или `Foo(args)` (call).
            // Разграничаваме по това дали след `)` следва `=`.
            let save = self.pos;
            let _name = self.expect_ident()?;
            self.expect_op(Op::LParen)?;
            let mut idx = Vec::new();
            loop {
                idx.push(self.parse_expr()?);
                if !self.maybe_op(Op::Comma) {
                    break;
                }
            }
            self.expect_op(Op::RParen)?;
            // `d(k1)(k2) = v` — ВЛОЖЕНО индексиране (Dictionary в Dictionary).
            //
            // ВАЖНО: влизаме тук САМО при ВТОРИ `(`, не при `.`. Причината:
            // `Range("C5").Value = 123` трябва да остане `MemberAssign` върху
            // Excel обект (виж по-долу), а не наш `IndexTargetAssign`.
            if self.is_op(Op::LParen) {
                let name = match self.tokens.get(save) {
                    Some(Token::Ident(s)) => s.clone(),
                    _ => return Err(VbaError::parse_at(self.pos, "expected an identifier")),
                };
                // Строим СЪЩАТА структура като `parse_postfix`: `Call`, не `Index`
                // (заради `Range("A1")` — там `(...)` е аргумент, а постфиксът
                // след него е `Expr::Index`).
                let base = Expr::Call {
                    name,
                    args: idx.clone(),
                };
                let chain = self.postfix_from(base)?;
                self.expect_op(Op::Eq)?;
                let value = self.parse_expr()?;
                return Ok(Stmt::IndexTargetAssign {
                    target: chain,
                    value,
                    is_set: false,
                });
            }
            if self.maybe_op(Op::Eq) {
                let value = self.parse_expr()?;
                let target = match self.tokens.get(save) {
                    Some(Token::Ident(s)) => s.clone(),
                    _ => return Err(VbaError::parse_at(self.pos, "expected an identifier")),
                };
                // `d(k) = v` за **неявен** Let. ВАЖНО: `info(COL_ID) = x` при
                // Dictionary е запис по ключ, не `IndexAssign` на масив.
                // Затова емитуваме `SetIndexAssign { is_set: false }` —
                // интерпретаторът решава по типа (Dictionary/Collection/масив).
                return Ok(Stmt::SetIndexAssign {
                    target,
                    index: idx,
                    value,
                    is_set: false,
                });
            }
            // `Range("C5").Value = 123` — член на израз, последван от `=`.
            if self.is_op(Op::Dot) {
                self.pos = save;
                if let Ok(obj) = self.parse_postfix() {
                    if self.maybe_op(Op::Eq) {
                        if let Some(stmt) = Self::member_assign_from(obj, self.parse_expr()?) {
                            return Ok(stmt);
                        }
                    }
                }
                self.pos = save;
            }
            // Не е assignment → цял израз + постфикси.
            // `Foo(...)` → Call, `Me.Range(..)(i)` → Index, `x.Range(..).Delete` → верига.
            self.pos = save;
            let expr = self.parse_postfix()?;
            if self.maybe_op(Op::Eq) {
                if let Some(stmt) = Self::member_assign_from(expr, self.parse_expr()?) {
                    return Ok(stmt);
                }
                return Err(VbaError::parse_at(
                    self.pos,
                    "the left side of `=` is not an object member",
                ));
            }
            return Ok(Stmt::ExprStmt { expr });
        }
        // `obj.Prop = value` — PropertyLet
        // `obj.Method args` (без скоби) — като `d.Add "a", 1`
        if matches!(self.peek2(), Token::Op(Op::Dot)) {
            // Първо опит: `rep.Range("A1").Value = x` / `obj.A.B = v` — цяла
            // верига от постфикси, последвана от `=`.
            let save = self.pos;
            if let Ok(obj) = self.parse_postfix() {
                if self.maybe_op(Op::Eq) {
                    if let Expr::Var(target) = obj {
                        let value = self.parse_expr()?;
                        return Ok(Stmt::Assign {
                            target,
                            value,
                            // Редът е на statement-а, не на целта.
                            line: self.current_line(),
                        });
                    }
                    if let Some(stmt) = Self::member_assign_from(obj, self.parse_expr()?) {
                        return Ok(stmt);
                    }
                }
            }
            self.pos = save;

            // Ред на statement-а — за lint L13 (и за диагностика по-нататък).
            let line = self.current_line();
            let obj = self.expect_ident()?;
            self.expect_op(Op::Dot)?;
            let method = self.expect_member_name()?;

            // `obj.Prop = value` → MemberAssign (Property Let)
            if self.maybe_op(Op::Eq) {
                let value = self.parse_expr()?;
                return Ok(Stmt::MemberAssign {
                    object: Expr::Var(obj),
                    member: method,
                    value,
                    is_set: false,
                });
            }

            let mut args = Vec::new();
            if self.maybe_op(Op::LParen) {
                if !self.maybe_op(Op::RParen) {
                    loop {
                        args.push(self.parse_call_arg_here()?);
                        if !self.maybe_op(Op::Comma) {
                            break;
                        }
                    }
                    self.expect_op(Op::RParen)?;
                }
            } else if !matches!(
                self.peek(),
                Token::Newline | Token::Eof | Token::Op(Op::Dot) | Token::Op(Op::Colon)
            ) {
                loop {
                    args.push(self.parse_call_arg_here()?);
                    if !self.maybe_op(Op::Comma) {
                        break;
                    }
                }
            }
            // `Rooms.Range("A11").EntireRow.Delete` — верига след извикването.
            // Парсваме цялата верига: ако след нея има `=`, това е присвояване
            // на член (`Rooms.Range(...) = arr`), иначе е израз-statement.
            if self.is_op(Op::Dot) {
                self.pos = save;
                let expr = self.parse_postfix()?;
                if self.maybe_op(Op::Eq) {
                    if let Some(stmt) = Self::member_assign_from(expr, self.parse_expr()?) {
                        return Ok(stmt);
                    }
                    return Err(VbaError::parse_at(
                        self.pos,
                        "the left side of `=` is not an object member",
                    ));
                }
                return Ok(Stmt::ExprStmt { expr });
            }
            return Ok(Stmt::CallStmt {
                name: format!("{}.{}", obj, method),
                args,
                line,
            });
        }
        self.parse_call_stmt()
    }

    /// Общ statement от израз: `[A1].Activate`, `Me.Hide`, `Me.Prop = 1`,
    /// `Me.List(i) = v`. Разчита на `parse_postfix`, за да покрие всички
    /// постфиксни форми; после гледа какво следва (`=`, край на ред).
    fn parse_ident_stmt_from_expr(&mut self) -> VbaResult<Stmt> {
        let expr = self.parse_postfix()?;
        if self.maybe_op(Op::Eq) {
            let value = self.parse_expr()?;
            if let Expr::Index { target, index } = &expr {
                if let Expr::Var(name) = target.as_ref() {
                    return Ok(Stmt::IndexAssign {
                        target: name.clone(),
                        index: index.clone(),
                        value,
                    });
                }
            }
            if let Some((object, member)) = Self::member_parts(expr) {
                return Ok(Stmt::MemberAssign {
                    object,
                    member,
                    value,
                    is_set: false,
                });
            }
            return Err(VbaError::parse_at(
                self.pos,
                "the left side of `=` is not an object member",
            ));
        }
        // `Me.Method args` — без скоби (VBA позволява)
        let line = self.current_line();
        if let Expr::Var(name) = &expr {
            if self.can_start_expr() && !self.is_op(Op::Comma) {
                let mut args = Vec::new();
                loop {
                    args.push(self.parse_call_arg_here()?);
                    if !self.maybe_op(Op::Comma) {
                        break;
                    }
                }
                return Ok(Stmt::CallStmt {
                    name: name.clone(),
                    args,
                    line,
                });
            }
            return Ok(Stmt::CallStmt {
                name: name.clone(),
                args: Vec::new(),
                line,
            });
        }
        // Верига върху ВГРАДЕН обект (`[A1].Activate`, `[A1].Value = 5`) — като
        // `WithExprStmt`: обектният модел е плейсхолдър, липсващ член не е
        // фатална грешка за statement.
        if let Some(member) = expr_to_index_member_path(&expr) {
            return Ok(Stmt::WithExprStmt { member });
        }
        // `Me.Method(args)` / `Me.Hide` — извикване върху `Me`.
        if let Expr::MemberCall { target, member, .. } = &expr {
            if matches!(target.as_ref(), Expr::Me) {
                return Ok(Stmt::CallStmt {
                    name: format!("Me.{}", member),
                    args: Vec::new(),
                    line,
                });
            }
        }
        Ok(Stmt::ExprStmt { expr })
    }

    fn parse_call_stmt(&mut self) -> VbaResult<Stmt> {
        // Ред на извикването — за lint L13. Снемa се ПРЕДИ името, за да е
        // редът на statement-а, не на следващия токен след аргументите.
        let line = self.current_line();
        let name = self.expect_ident()?;
        // `Call obj.Method(args)` — маршрутизираме през `member_call`.
        if self.maybe_op(Op::Dot) {
            let member = self.expect_ident()?;
            let mut args = Vec::new();
            if self.maybe_op(Op::LParen) {
                if !self.maybe_op(Op::RParen) {
                    loop {
                        args.push(self.parse_call_arg_here()?);
                        if !self.maybe_op(Op::Comma) {
                            break;
                        }
                    }
                    self.expect_op(Op::RParen)?;
                }
            // `:` също слага край (иначе `Disk.Item(1), 2: Foo` не спира).
            } else if !matches!(
                self.peek(),
                Token::Newline | Token::Eof | Token::Op(Op::Colon)
            ) {
                loop {
                    args.push(self.parse_call_arg_here()?);
                    if !self.maybe_op(Op::Comma) {
                        break;
                    }
                }
            }
            return Ok(Stmt::CallStmt {
                name: format!("{}.{}", name, member),
                args,
                line,
            });
        }
        let mut args = Vec::new();
        if self.is_op(Op::LParen) {
            self.bump();
            if !self.maybe_op(Op::RParen) {
                loop {
                    args.push(self.parse_call_arg_here()?);
                    if !self.maybe_op(Op::Comma) {
                        break;
                    }
                }
                self.expect_op(Op::RParen)?;
            }
            Ok(Stmt::CallStmt { name, args, line })
        } else if matches!(
            self.peek(),
            Token::Newline | Token::Eof | Token::Op(Op::Colon)
        ) {
            // ВАЖНО: голо име БЕЗ аргументи и БЕЗ `(` е извикване САМО ако е
            // дефиниран `Sub` (или вграден statement-подобен builtin).
            //
            // Преди тук ВИНАГИ се връщаше `CallStmt { args: [] }`. Два проблема:
            //   1) `parse_call_arg` хващаше токените от СЛЕДВАЩИЯ ред —
            //      `TryMoneyValue = True` ставаше `CallStmt{TryMoneyValue,[True]}`
            //      и парсерът гърмеше на `#` от `100#` (modApp.bas:535);
            //   2) `Inner` на собствен ред трябва ДА е извикване (регресия
            //      в `resume_next_in_nested_procedure_does_not_loop`).
            //
            // Затова: `Sub` → извикване; всичко друго → израз (NoOp).
            //
            // `builtins` съзнателно НЕ се ползва тук: `parser` не зависи от
            // `builtins` (архитектурно правило — виж .clinerules §7). Вградените
            // процедури, които се викат като statement, се разпознават по-долу
            // като `ExprStmt` — интерпретаторът ги изпълнява и така.
            if self.known_subs.contains(&name.to_lowercase()) {
                Ok(Stmt::CallStmt {
                    name,
                    args: Vec::new(),
                    line,
                })
            } else {
                Ok(Stmt::ExprStmt {
                    expr: Expr::Var(name),
                })
            }
        } else {
            loop {
                args.push(self.parse_call_arg_here()?);
                if !self.maybe_op(Op::Comma) {
                    break;
                }
            }
            Ok(Stmt::CallStmt { name, args, line })
        }
    }

    fn parse_debug_print(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::Debug)?;
        self.expect_op(Op::Dot)?;
        // Debug.Print или Debug.Assert
        if self.is_kw(Keyword::Print) {
            self.pos += 1;
        } else if self.is_kw(Keyword::Assert) {
            self.pos += 1;
            let cond = self.parse_expr()?;
            return Ok(Stmt::DebugAssert { cond });
        } else {
            return Err(VbaError::parse_at(
                self.pos,
                "Debug. expects Print or Assert",
            ));
        }
        let mut parts = Vec::new();
        let mut trailing = false;
        loop {
            // ВАЖНО: `Else` също слага край на аргументите. Без това
            //   `If c Then Debug.Print "a" Else Debug.Print "b"`
            // гърми с "unexpected token in expression: Keyword(Else)" — `Else`
            // влиза в `parse_expr()`. Едноредовият `If ... Else` е валиден VBA.
            //
            // `:` също е край — `Debug.Print "a": Debug.Print "b"` (намерено
            // при файловата група). Без това `:` влиза в `parse_expr()`.
            if matches!(
                self.peek(),
                Token::Newline | Token::Eof | Token::Keyword(Keyword::Else) | Token::Op(Op::Colon)
            ) {
                break;
            }
            // `;` — залепва (без разделител). ВАЖНО: `;` в КРАЯ на statement-а
            // значи „без нов ред“ (`Debug.Print "x";`), затова `trailing`
            // се вдига само тогава и се сваля при всеки следващ аргумент.
            if self.maybe_op(Op::Semi) {
                trailing = true;
                continue;
            }
            if self.maybe_op(Op::Comma) {
                parts.push(Expr::Str("\t".to_string()));
                trailing = false;
                continue;
            }
            // `Debug.Print .recordCount` — With-relative израз като аргумент.
            // Записваме като `Var(".recordCount")`; интерпретаторът го
            // разрешава спрямо `with_stack`.
            if self.is_op(Op::Dot) {
                parts.push(self.parse_dot_relative_expr()?);
                trailing = false;
                continue;
            }
            parts.push(self.parse_expr()?);
            trailing = false;
        }
        Ok(Stmt::DebugPrint { parts, trailing })
    }

    /// `.member.chained` като израз (в `Debug.Print .x`, `.x` вътре в `With`).
    /// Резултатът е `Var(".member")` / `MemberCall { target: Var(".a"), ... }`
    /// — интерпретаторът ги разрешава спрямо `with_stack`.
    fn parse_dot_relative_expr(&mut self) -> VbaResult<Expr> {
        self.expect_op(Op::Dot)?;
        let first = self.expect_member_name()?;
        let mut e = Expr::Var(format!(".{}", first));
        // ВАЖНО: `.Item("k")` — скобите са част от СЪЩИЯ member, не следващ.
        // Преди тук `("k")` се губеше и `.Item("k")` връщаше ключа, не стойността.
        if self.is_op(Op::LParen) {
            self.bump();
            let mut args = Vec::new();
            if !self.maybe_op(Op::RParen) {
                loop {
                    args.push(self.parse_call_arg_here()?);
                    if !self.maybe_op(Op::Comma) {
                        break;
                    }
                }
                self.expect_op(Op::RParen)?;
            }
            e = Expr::MemberCall {
                target: Box::new(e),
                member: first.clone(),
                args,
            };
        }
        loop {
            if !self.is_op(Op::Dot) {
                break;
            }
            self.bump();
            let member = self.expect_member_name()?;
            let mut args = Vec::new();
            let mut has_parens = false;
            if self.maybe_op(Op::LParen) {
                has_parens = true;
                if !self.maybe_op(Op::RParen) {
                    loop {
                        args.push(self.parse_call_arg_here()?);
                        if !self.maybe_op(Op::Comma) {
                            break;
                        }
                    }
                    self.expect_op(Op::RParen)?;
                }
            }
            e = if has_parens {
                Expr::MemberCall {
                    target: Box::new(e),
                    member,
                    args,
                }
            } else {
                Expr::Member {
                    target: Box::new(e),
                    member,
                }
            };
        }
        Ok(e)
    }

    fn parse_if(&mut self) -> VbaResult<Stmt> {
        // Редът на `If` — за lint L13 (извикване-израз в условието няма
        // собствен ред в AST-а).
        let line = self.current_line();
        self.expect_keyword(Keyword::If)?;
        let cond = self.parse_expr()?;
        self.expect_keyword(Keyword::Then)?;
        let mut branches = Vec::new();
        let mut else_body = None;

        if !matches!(self.peek(), Token::Newline | Token::Eof) {
            // Едноредов: If cond Then stmt [Else stmt]
            let stmt = self.parse_stmt()?;
            branches.push((cond, vec![stmt]));
            if self.maybe_keyword(Keyword::Else) {
                let else_stmt = self.parse_stmt()?;
                else_body = Some(vec![else_stmt]);
            }
            return Ok(Stmt::If {
                branches,
                else_body,
                line,
            });
        }
        self.skip_newlines();
        let body = self.parse_if_block()?;
        branches.push((cond, body));

        loop {
            self.skip_newlines();
            if self.is_kw(Keyword::ElseIf) {
                self.bump();
                let c = self.parse_expr()?;
                self.expect_keyword(Keyword::Then)?;
                self.skip_newlines();
                let body = self.parse_if_block()?;
                branches.push((c, body));
                continue;
            }
            if self.is_kw(Keyword::Else) {
                self.bump();
                self.skip_newlines();
                let eb = self.parse_if_block()?;
                else_body = Some(eb);
                self.skip_newlines();
            }
            break;
        }
        self.expect_keyword(Keyword::End)?;
        self.expect_keyword(Keyword::If)?;
        Ok(Stmt::If {
            branches,
            else_body,
            line,
        })
    }

    fn parse_if_block(&mut self) -> VbaResult<Vec<Stmt>> {
        let mut body = Vec::new();
        loop {
            self.skip_newlines();
            if self.at_eof() {
                return Err(VbaError::parse_at(self.pos, "missing End If"));
            }
            if self.is_kw(Keyword::End) {
                if let Token::Keyword(Keyword::If) = self.peek2() {
                    break;
                }
            }
            if self.is_kw(Keyword::ElseIf) || self.is_kw(Keyword::Else) {
                break;
            }
            let stmt = self.parse_stmt()?;
            body.push(stmt);
        }
        Ok(body)
    }

    /// Парсва `For i = a To b [Step s]` или `For Each x In arr`.
    fn parse_for_or_foreach(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::For)?;
        if self.maybe_keyword(Keyword::Each) {
            let var = self.expect_ident()?;
            self.expect_keyword(Keyword::In)?;
            let iterable = self.parse_expr()?;
            self.skip_newlines();
            let body = self.parse_until(&[Keyword::Next])?;
            self.expect_keyword(Keyword::Next)?;
            if let Token::Ident(_) = self.peek() {
                self.pos += 1;
            }
            return Ok(Stmt::ForEach {
                var,
                iterable,
                body,
            });
        }
        self.parse_for_body()
    }

    fn parse_for_body(&mut self) -> VbaResult<Stmt> {
        let var = self.expect_ident()?;
        self.expect_op(Op::Eq)?;
        let start = self.parse_expr()?;
        self.expect_keyword(Keyword::To)?;
        let end = self.parse_expr()?;
        let step = if self.maybe_keyword(Keyword::Step) {
            Some(self.parse_expr()?)
        } else {
            None
        };
        self.skip_newlines();
        let body = self.parse_until(&[Keyword::Next])?;
        self.expect_keyword(Keyword::Next)?;
        if let Token::Ident(_) = self.peek() {
            self.pos += 1;
        }
        Ok(Stmt::For {
            var,
            start,
            end,
            step,
            body,
        })
    }

    /// Парсва една граница: `10` (0-based) или `1 To 10`.
    fn parse_bound(&mut self) -> VbaResult<(Expr, Expr)> {
        let first = self.parse_expr()?;
        if self.maybe_keyword(Keyword::To) {
            let upper = self.parse_expr()?;
            Ok((first, upper))
        } else {
            // `Dim a(10)` → 0 To 10 (VBA default)
            Ok((Expr::Int(0), first))
        }
    }

    /// Парсва `ReDim [Preserve] a(1 To 10)` / `ReDim [Preserve] a(1 To 5, 1 To 5)`.
    fn parse_redim(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::ReDim)?;
        let preserve = self.maybe_keyword(Keyword::Preserve);
        let target = self.expect_ident()?;
        self.expect_op(Op::LParen)?;
        let mut bounds = Vec::new();
        loop {
            bounds.push(self.parse_bound()?);
            if !self.maybe_op(Op::Comma) {
                break;
            }
        }
        self.expect_op(Op::RParen)?;
        Ok(Stmt::ReDim {
            target,
            bounds,
            preserve,
        })
    }

    /// Парсва `Erase arr` — изчиства масив.
    ///
    /// Издава `Stmt::Erase` (не `Assign Empty`), защото семантиката зависи
    /// от това дали масивът е фиксиран: фиксираният запазва границите и
    /// нулира елементите, динамичният се освобождава. Виж `ast::Stmt::Erase`.
    fn parse_erase(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::Erase)?;
        let target = self.expect_ident()?;
        // `Erase a, b` — VBA допуска списък; тук само първият (документирано).
        Ok(Stmt::Erase { target })
    }

    fn parse_do(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::Do)?;
        let mut until = false;
        let mut cond = None;
        let mut post = false;
        if self.maybe_keyword(Keyword::While) {
            cond = Some(self.parse_expr()?);
        } else if self.maybe_keyword(Keyword::Until) {
            until = true;
            cond = Some(self.parse_expr()?);
        }
        self.skip_newlines();
        let body = self.parse_until(&[Keyword::Loop])?;
        self.expect_keyword(Keyword::Loop)?;
        if self.maybe_keyword(Keyword::While) {
            post = true;
            cond = Some(self.parse_expr()?);
        } else if self.maybe_keyword(Keyword::Until) {
            post = true;
            until = true;
            cond = Some(self.parse_expr()?);
        }
        let cond = cond.unwrap_or(Expr::Bool(true));
        Ok(Stmt::DoWhile {
            cond,
            body,
            until,
            post,
        })
    }

    fn parse_while(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::While)?;
        let cond = self.parse_expr()?;
        self.skip_newlines();
        let body = self.parse_until(&[Keyword::Wend])?;
        self.expect_keyword(Keyword::Wend)?;
        Ok(Stmt::While { cond, body })
    }

    fn parse_select(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::Select)?;
        self.expect_keyword(Keyword::Case)?;
        let subject = self.parse_expr()?;
        self.skip_newlines();
        let mut arms = Vec::new();

        while !self.at_eof() {
            self.skip_newlines();
            if self.is_kw(Keyword::End) || !self.is_kw(Keyword::Case) {
                break;
            }
            self.bump(); // Case

            // Case Else
            let clause = if self.maybe_keyword(Keyword::Else) {
                CaseClause::Else
            } else {
                self.parse_case_clause()?
            };

            self.skip_newlines();
            let body = self.parse_until(&[Keyword::Case, Keyword::End])?;
            arms.push(CaseArm { clause, body });
        }
        self.expect_keyword(Keyword::End)?;
        self.expect_keyword(Keyword::Select)?;
        Ok(Stmt::SelectCase { subject, arms })
    }

    /// Парсва един `Case` клон: `1, 2, 3` или `1 To 5` или `Is > x`.
    /// Връща един `CaseClause`, като за смесени (напр. `Case 1, 3 To 5`)
    /// дава `Values([...])` за простите и отделен `Range`, ако е само range.
    fn parse_case_clause(&mut self) -> VbaResult<CaseClause> {
        // `Case Is > 5`
        if self.is_kw(Keyword::Is) {
            self.bump();
            let op = self.parse_compare_op()?;
            let rhs = self.parse_expr()?;
            return Ok(CaseClause::Is(op, rhs));
        }

        // `Case 1 To 5` / `Case "a" To "z"` / `Case Red To Green` (Enum)
        let first = self.parse_expr()?;
        if self.maybe_keyword(Keyword::To) {
            let to = self.parse_expr()?;
            return Ok(CaseClause::Range(first, to));
        }

        // `Case 1, 2, 3` И смесени списъци: `Case 1, 3 To 5, Is > 10`.
        //
        // VBA позволява range и `Is` В СПИСЪК. Затова събираме отделни
        // клаузи и ги обединяваме в `CaseClause::AnyOf`.
        let mut items: Vec<CaseClause> = vec![CaseClause::Values(vec![first])];
        while self.maybe_op(Op::Comma) {
            if self.is_kw(Keyword::Is) {
                self.bump();
                let op = self.parse_compare_op()?;
                let rhs = self.parse_expr()?;
                items.push(CaseClause::Is(op, rhs));
                continue;
            }
            let e = self.parse_expr()?;
            if self.maybe_keyword(Keyword::To) {
                let to = self.parse_expr()?;
                items.push(CaseClause::Range(e, to));
            } else {
                items.push(CaseClause::Values(vec![e]));
            }
        }
        if items.len() == 1 {
            Ok(items.pop().unwrap())
        } else {
            Ok(CaseClause::AnyOf(items))
        }
    }

    /// Парсва оператор за сравнение (`>`, `<`, `>=`, `<=`, `=`, `<>`).
    fn parse_compare_op(&mut self) -> VbaResult<BinOp> {
        match self.peek() {
            Token::Op(Op::Eq) => {
                self.bump();
                Ok(BinOp::Eq)
            }
            Token::Op(Op::Ne) => {
                self.bump();
                Ok(BinOp::Ne)
            }
            Token::Op(Op::Lt) => {
                self.bump();
                Ok(BinOp::Lt)
            }
            Token::Op(Op::Le) => {
                self.bump();
                Ok(BinOp::Le)
            }
            Token::Op(Op::Gt) => {
                self.bump();
                Ok(BinOp::Gt)
            }
            Token::Op(Op::Ge) => {
                self.bump();
                Ok(BinOp::Ge)
            }
            other => Err(VbaError::parse_at(
                self.pos,
                format!("expected a comparison operator, got {:?}", other),
            )),
        }
    }

    /// Парсва `On Error GoTo <label>` / `On Error Resume Next` / `On Error GoTo 0`.
    fn parse_on_error(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::On)?;
        self.expect_keyword(Keyword::Error)?;
        // `GoTo <label>` или `GoTo 0`
        if self.maybe_keyword(Keyword::GoTo) {
            if let Token::Int(0) = self.peek() {
                self.bump();
                return Ok(Stmt::OnError {
                    kind: OnErrorKind::GoToZero,
                });
            }
            let label = self.expect_ident()?;
            return Ok(Stmt::OnError {
                kind: OnErrorKind::GoTo(label),
            });
        }
        // `Resume Next`
        if self.maybe_keyword(Keyword::Resume) {
            self.expect_keyword(Keyword::Next)?;
            return Ok(Stmt::OnError {
                kind: OnErrorKind::ResumeNext,
            });
        }
        Err(VbaError::parse_at(
            self.pos,
            format!("On Error: expected GoTo or Resume, got {:?}", self.peek()),
        ))
    }

    /// Парсва `Resume` / `Resume Next`.
    fn parse_resume(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::Resume)?;
        let kind = if self.maybe_keyword(Keyword::Next) {
            ResumeKind::Next
        } else {
            ResumeKind::Normal
        };
        Ok(Stmt::Resume { kind })
    }
    fn parse_with(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::With)?;
        // `With ws.Range("A2:A" & lastRow)` — целта е произволен израз, но
        // ако някой извикващ член върне грешка, пазим първия.
        let target = self.parse_expr()?;
        self.skip_newlines();
        let body = self.parse_until(&[Keyword::End])?;
        // Очакваме `End With`
        self.expect_keyword(Keyword::End)?;
        if !self.is_kw(Keyword::With) {
            return Err(VbaError::parse_at(
                self.pos,
                format!("expected 'With' after End, got {:?}", self.peek()),
            ));
        }
        self.bump();
        Ok(Stmt::With { target, body })
    }

    /// Парсва `.name = value` или верига `.name(...)...` — With-relative.
    ///
    /// `With ws` позволява:
    ///   * `.Value = 1`            → `WithAssign`
    ///   * `.ClearContents`        → `WithCall`
    ///   * `.font.Bold = True`     → `WithMemberAssign` (obj=With, member="font.Bold")
    ///   * `.Range(..).EntireRow.Delete` / `.Cells(1, 1).EntireRow.Delete Shift:=xlUp`
    ///                             → `WithExprStmt` (върху `With`-target + `.name...`)
    fn parse_with_relative(&mut self) -> VbaResult<Stmt> {
        let expr = self.parse_postfix()?;
        // `.name = value` → WithAssign (Property Let на With-target)
        // `.name = value` → WithAssign (Property Let на With-target)
        if self.maybe_op(Op::Eq) {
            let value = self.parse_expr()?;
            if let Expr::Var(m) = &expr {
                return Ok(Stmt::WithAssign {
                    name: m.clone(),
                    value,
                });
            }
            if let Some(member) = expr_to_member_path(&expr) {
                return Ok(Stmt::WithMemberAssign { member, value });
            }
            return Err(VbaError::parse_at(
                self.pos,
                "the left side of `.x =` is not a member path",
            ));
        }
        match &expr {
            // `.ClearContents` / `.MoveLast` / `.Select` — прост метод без
            // аргументи, ИЛИ `.Method arg1, arg2` (вкл. named args:
            // `.TextToColumns Destination:=..., DataType:=...`) — без скоби.
            Expr::Var(m) => {
                // ВАЖНО: `parse_postfix` оставя ВОДЕЩАТА ТОЧКА в името
                // (`.Add`), за да се различава With-relative от обикновен израз.
                // За `WithCall` името трябва да е БЕЗ точка — иначе
                // `member_call(obj, ".add", ...)` → "unsupported method".
                let call_name = m.strip_prefix('.').unwrap_or(m).to_string();
                if !self.can_start_expr() && !self.at_named_arg() {
                    return Ok(Stmt::WithCall {
                        name: call_name,
                        args: Vec::new(),
                    });
                }
                let mut args = Vec::new();
                loop {
                    args.push(self.parse_call_arg_here()?);
                    if !self.maybe_op(Op::Comma) {
                        break;
                    }
                }
                Ok(Stmt::WithCall {
                    name: call_name,
                    args,
                })
            }
            // `.Method(args)` — един member call
            Expr::MemberCall {
                target,
                member,
                args,
            } if matches!(target.as_ref(), Expr::Var(n) if n.starts_with('.')) => {
                let mut vals = Vec::new();
                for a in args {
                    vals.push(a.clone());
                }
                Ok(Stmt::WithCall {
                    name: member.clone(),
                    args: vals,
                })
            }
            // Верига: `.Range(..).EntireRow.Delete` → израз-statement
            Expr::Index { .. } | Expr::Member { .. } | Expr::MemberCall { .. } => {
                match expr_to_member_path(&expr) {
                    Some(member) => Ok(Stmt::WithExprStmt { member }),
                    None => Ok(Stmt::ExprStmt { expr }),
                }
            }
            _ => Ok(Stmt::ExprStmt { expr }),
        }
    }

    /// Довършва member-верига след `With`-relative начало — вече не се ползва
    /// (заменено от `expr_to_member_path`).
    fn parse_exit(&mut self) -> VbaResult<Stmt> {
        self.expect_keyword(Keyword::Exit)?;
        let kind = match self.peek().clone() {
            Token::Keyword(Keyword::For) => {
                self.bump();
                Some("For".to_string())
            }
            Token::Keyword(Keyword::Do) => {
                self.bump();
                Some("Do".to_string())
            }
            Token::Keyword(Keyword::Sub) => {
                self.bump();
                Some("Sub".to_string())
            }
            Token::Keyword(Keyword::Function) => {
                self.bump();
                Some("Function".to_string())
            }
            // `Exit Property` — Property Get/Let/Set (VBA рядкост, но валидно)
            Token::Keyword(Keyword::Property) => {
                self.bump();
                Some("Property".to_string())
            }
            _ => None,
        };
        Ok(Stmt::Exit { kind })
    }

    fn parse_until(&mut self, terminators: &[Keyword]) -> VbaResult<Vec<Stmt>> {
        let mut body = Vec::new();
        loop {
            self.skip_newlines();
            if self.at_eof() {
                return Err(VbaError::parse_at(self.pos, "unexpected end of file"));
            }
            if terminators.iter().any(|kw| self.is_kw(*kw)) {
                break;
            }
            let stmt = self.parse_stmt()?;
            body.push(stmt);
            // `x = 1: y = 2` — двоеточието разделя statements на един ред.
            self.skip_colons();
        }
        Ok(body)
    }

    // -----------------------------------------------------------------
    // Изрази — приоритети като VBA
    // -----------------------------------------------------------------
    fn parse_expr(&mut self) -> VbaResult<Expr> {
        // `Ident := expr` — named argument (`Find(What:="*")`).
        //
        // Името се ЗАПАЗВА като `Expr::Named`. Преди се изхвърляше и това
        // чупеше две неща:
        //   * `Foo(b:=2)` подаваше `2` като **първи** аргумент (тихо грешно);
        //   * `Foo(1, b:=2)` и `Foo(1)` изглеждаха еднакво за lint L13
        //     (`Argument not optional`).
        // Интерпретаторът оценява `Expr::Named` като вътрешния израз, значи
        // поведението за COM методите (`Find(What:="*")`) не се променя.
        // `Type:=` — `Type` е VBA keyword, но се ползва като име на параметър.
        if self.at_named_arg() {
            let name = match self.bump() {
                Token::Ident(s) => s,
                Token::Keyword(kw) => keyword_as_name(kw).to_string(),
                other => {
                    return Err(VbaError::parse_at(
                        self.pos,
                        format!("expected a parameter name before `:=`, got {:?}", other),
                    ))
                }
            };
            self.bump(); // :=
            let value = self.parse_binary(0)?;
            return Ok(Expr::Named {
                name,
                value: Box::new(value),
            });
        }
        self.parse_binary(0)
    }

    /// Приоритетно изкачване (precedence climbing).
    ///
    /// ## Таблица (learn.microsoft.com, Operator precedence)
    ///
    /// | Ниво | Оператори | Асоциативност |
    /// |---|---|---|
    /// | 10 | `^` | **дясна** — виж `parse_power` |
    /// | 9 | `*` `/` | лява |
    /// | 8 | `\` | лява |
    /// | 7 | `Mod` | лява |
    /// | 6 | `+` `-` | лява |
    /// | 5 | `&` | лява |
    /// | 4 | `=` `<>` `<` `<=` `>` `>=` `Is` `Like` | лява |
    /// | 3 | `Not` | **унарен, обгражда цялото сравнение** |
    /// | 2 | `And` | лява |
    /// | 1 | `Or` | лява |
    /// | 0 | `Xor` | лява |
    ///
    /// ⚠️ **`Not` е логически оператор и стои ПОД сравненията** — така
    /// `Not 1 = 2` е `Not (1 = 2)`, а не `(Not 1) = 2`. Преди тук беше
    /// унарен на ниво `parse_unary` и даваше грешен резултат (измерено:
    /// `Not 1 = 2` → `False`, VBA → `True`). Виж `_FIXED.md`, бъг 57.
    ///
    /// Забележка: `Xor` в VBA е **между** `Or` и `Eqv`; тук `Xor` е най-
    /// ниското ниво, защото `Eqv`/`Imp` не се поддържат.
    fn parse_binary(&mut self, min_bp: u8) -> VbaResult<Expr> {
        // `Not` се хваща тук, преди изкачването: обгражда цял `parse_binary(3)`
        // и така сравненията вътре се оценяват първи.
        //
        // ВАЖНО: резултатът НЕ се връща направо — `Not a = b And c` трябва
        // да продължи с `And` във външния цикъл. Затова само подменяме `lhs`.
        let mut lhs = if min_bp <= NOT_BP && self.is_kw(Keyword::Not) {
            self.bump();
            let e = self.parse_binary(NOT_BP + 1)?;
            Expr::Unary {
                op: UnOp::Not,
                operand: Box::new(e),
            }
        } else {
            self.parse_unary()?
        };
        loop {
            let (op, bp) = match self.peek_binop() {
                Some(x) => x,
                None => break,
            };
            if bp < min_bp {
                break;
            }
            self.bump();
            let rhs = self.parse_binary(bp + 1)?;
            lhs = combine_binop(op, lhs, rhs);
        }
        Ok(lhs)
    }

    /// `операнд ('^' операнд)*` — **дясно-асоциативно**, най-висок приоритет.
    ///
    /// `2 ^ 3 ^ 2` е `2 ^ (3 ^ 2)` = **512** (преди даваше 64 — ляво-асоциативно).
    ///
    /// ⚠️ `^` е **единственият** оператор, който не живее в `peek_binop` —
    /// там би станал ляво-асоциативен. Ако някога добавиш `^` в
    /// `peek_binop`, този тест ще падне: `bug57_pow_is_right_associative`.
    fn parse_power(&mut self) -> VbaResult<Expr> {
        let base = self.parse_postfix()?;
        if self.is_op(Op::Caret) {
            self.bump();
            let exp = self.parse_power()?; // рекурсия надясно
            return Ok(Expr::Binary {
                op: BinOp::Pow,
                left: Box::new(base),
                right: Box::new(exp),
            });
        }
        Ok(base)
    }

    /// Унарен `-` и `+`.
    ///
    /// ## Приоритет (learn.microsoft.com, Operator precedence)
    ///
    /// | Израз | VBA | Преди тук |
    /// |---|---|---|
    /// | `-2 ^ 2` | **-4** (`^` е над унарния минус) | 4 ❌ |
    ///
    /// Затова унарният минус вика `parse_power`, а не `parse_unary`:
    ///
    /// ```text
    /// -2 ^ 2   →  -(2 ^ 2)      (Binary[Pow] вътре в Unary[Neg])
    /// ```
    ///
    /// ⚠️ **`Not` НЕ е тук.** В VBA `Not` е **логически** оператор и стои
    /// **под** сравненията: `Not 1 = 2` е `Not (1 = 2)` = `True`. Затова
    /// се обработва в `parse_binary` на ниво `NOT_BP`.
    fn parse_unary(&mut self) -> VbaResult<Expr> {
        if self.is_op(Op::Minus) {
            self.bump();
            // `-2 ^ 2` = -(2^2): операндът минава през `parse_power`.
            let e = self.parse_power()?;
            return Ok(Expr::Unary {
                op: UnOp::Neg,
                operand: Box::new(e),
            });
        }
        if self.is_op(Op::Plus) {
            self.bump();
            return self.parse_unary();
        }
        // ВАЖНО: `parse_power`, не `parse_postfix` — иначе `2 ^ 3` никога не
        // стига до обработката на `^` (тя живее само в `parse_power`).
        self.parse_power()
    }

    fn parse_postfix(&mut self) -> VbaResult<Expr> {
        let e = self.parse_primary()?;
        self.postfix_from(e)
    }

    /// Прилага постфиксите (`.member`, `.Method(args)`, `(i)`) върху вече
    /// парснат начален израз `e`.
    fn postfix_from(&mut self, e: Expr) -> VbaResult<Expr> {
        let mut e = e;
        // Постфикси в цикъл, в който са разрешени и двата вида:
        //   * `Foo(...)(i)` / `Me.Range(..)(i)` — индексиране на извикване
        //     (`a(i)` за обикновено име се обработва в `expr_after_name`);
        //   * `.member` — верига `me.Field.Text`, `Len(x) = 0` (след `)`),
        //     `Cells(1, 1).Value`, `Me.Range("A1").EntireRow`.
        loop {
            // `(...)` след извикване (`Foo()(i)`), след индексиране
            // (`d("k")("k2")` — Dictionary, върнат от Dictionary), след
            // `.member` (`d.Items(0)`… виж по-долу) или след израз в скоби.
            //
            // ВАЖНО: `Expr::Var(..)` СЪЗНАТЕЛНО НЕ е в списъка.
            //
            // Преди тук имаше `|| matches!(&e, Expr::Var(n) if n.starts_with('.'))`
            // — „With-relative име е callable“. Това беше **мъртъв код**, защото
            // `parse_primary` обработва `Op(Dot)` отделно (виж `Token::Op(Op::Dot)`
            // там) и връща `MemberCall` директно, без да минава през
            // `postfix_from`. Затова клонът никога не се изпълняваше за
            // `.Item("k")`, но СЕ изпълняваше за обикновено име:
            //
            //   `Err.Clear "..."`-подобна форма без скоби, последвана от ред,
            //   започващ със скоба: `Err.Clear: (a) = 1` → `Err.Clear (a = 1)`
            //   → `unexpected token in expression: Op(Colon)`.
            //
            // Без `Var(..)` (и с изключването по-долу) скобата остава за
            // следващия statement и двоеточието работи.
            let callable = matches!(
                e,
                Expr::Call { .. }
                    | Expr::MemberCall { .. }
                    | Expr::Member { .. }
                    | Expr::Index { .. }
                    | Expr::Paren(_)
            );
            // Име без изреждане пред скобата е **индексиране** (`a(i)`), а то
            // се обработва от `expr_after_name` / `Ident` клона. Тук НЕ бива
            // да го пипаме — иначе скоба от следващ statement се гълта.
            if self.is_op(Op::LParen) && callable {
                self.bump();
                let mut idx = Vec::new();
                if !self.maybe_op(Op::RParen) {
                    loop {
                        idx.push(self.parse_expr()?);
                        if !self.maybe_op(Op::Comma) {
                            break;
                        }
                    }
                    self.expect_op(Op::RParen)?;
                }
                e = Expr::Index {
                    target: Box::new(e),
                    index: idx,
                };
                continue;
            }
            if !self.is_op(Op::Dot) {
                break;
            }
            self.bump();
            let member = self.expect_member_name()?;
            let mut args = Vec::new();
            let mut has_parens = false;
            // ВАЖНО: `(` се проверява ПРЕДИ евристиката за извикване без
            // скоби — иначе `.Range(.Cells(..))` се разпознава погрешно.
            if self.is_op(Op::LParen) {
                self.bump();
                has_parens = true;
                if !self.maybe_op(Op::RParen) {
                    loop {
                        args.push(self.parse_call_arg_here()?);
                        if !self.maybe_op(Op::Comma) {
                            break;
                        }
                    }
                    self.expect_op(Op::RParen)?;
                }
            }
            if has_parens {
                // With-relative `.name(...)` — остава MemberCall върху `.name`,
                // за да го разпознае `parse_with_relative` / интерпретаторът.
                if let Expr::Var(obj) = &e {
                    if !obj.starts_with('.') {
                        let fname = format!("{}.{}", obj, member);
                        e = Expr::Call { name: fname, args };
                        continue;
                    }
                }
                // `Worksheets("S").Range("A1")` — член с аргументи върху израз.
                e = Expr::MemberCall {
                    target: Box::new(e),
                    member,
                    args,
                };
                continue;
            }
            // `obj.Method arg1, arg2` — извикване БЕЗ скоби (VBA позволява).
            // Само когато след member-а има аргумент, а не `=`, `.`, край на ред.
            if !has_parens
                && (self.can_start_expr() || self.at_named_arg())
                && !matches!(
                    self.peek(),
                    Token::Newline | Token::Eof | Token::Op(Op::Eq) | Token::Op(Op::Dot)
                )
                && !self.is_op(Op::RParen)
                && !self.is_op(Op::Comma)
                && !self.is_op(Op::Colon)
            {
                let mut args = Vec::new();
                loop {
                    args.push(self.parse_call_arg_here()?);
                    if !self.maybe_op(Op::Comma) {
                        break;
                    }
                }
                let target = Box::new(e);
                e = Expr::MemberCall {
                    target,
                    member,
                    args,
                };
                continue;
            }
            e = Expr::Member {
                target: Box::new(e),
                member,
            };
            // `.`-веригата продължава в началото на цикъла.
        }
        Ok(e)
    }

    /// Довършва израз, чието начало вече е разпознато (`Me`, `[A1]`), като
    /// приложи същите постфикси като `parse_postfix`: `.member`,
    /// `.Method(args)`, `(i)` след извикване.
    fn parse_postfix_tail(&mut self, e: Expr) -> VbaResult<Expr> {
        self.postfix_from(e)
    }

    /// Може ли текущият токен да започне израз?
    ///
    /// ВАЖНО: `Token::Keyword(_)` НЕ е достатъчно — иначе `x.Value Then`
    /// става `x.Value(Then)` и `If` се счупва. Затова списъкът е точен.
    fn can_start_expr(&self) -> bool {
        matches!(
            self.peek(),
            Token::Ident(_)
                | Token::Int(_)
                | Token::Float(_)
                | Token::Str(_)
                | Token::DateLit(_)
                | Token::Op(Op::LParen)
                | Token::Op(Op::LBracket)
                | Token::Keyword(Keyword::Not)
                | Token::Keyword(Keyword::New)
                | Token::Keyword(Keyword::Me)
                | Token::Keyword(Keyword::True)
                | Token::Keyword(Keyword::False)
                | Token::Keyword(Keyword::Nothing)
                | Token::Keyword(Keyword::Empty)
                | Token::Keyword(Keyword::Null)
        )
    }

    /// Named-аргумент ли започва тук (`Type:=x`)? `Type` е keyword, затова
    /// не може да се покрие с `can_start_expr`.
    fn at_named_arg(&self) -> bool {
        matches!(self.peek(), Token::Ident(_) | Token::Keyword(_))
            && matches!(self.peek2(), Token::Op(Op::ColonEq))
    }

    fn parse_primary(&mut self) -> VbaResult<Expr> {
        let tok = self.peek().clone();
        match tok {
            Token::Int(n) => {
                self.bump();
                Ok(Expr::Int(n))
            }
            Token::Float(f) => {
                self.bump();
                Ok(Expr::Float(f))
            }
            Token::Str(s) => {
                self.bump();
                Ok(Expr::Str(s))
            }
            Token::DateLit(serial) => {
                self.bump();
                Ok(Expr::DateLit(serial))
            }
            Token::Keyword(Keyword::True) => {
                self.bump();
                Ok(Expr::Bool(true))
            }
            Token::Keyword(Keyword::False) => {
                self.bump();
                Ok(Expr::Bool(false))
            }
            Token::Keyword(Keyword::Empty) => {
                self.bump();
                Ok(Expr::Empty)
            }
            Token::Keyword(Keyword::Null) => {
                self.bump();
                Ok(Expr::Null)
            }
            Token::Keyword(Keyword::Nothing) => {
                self.bump();
                Ok(Expr::Nothing)
            }
            Token::Keyword(Keyword::New) => {
                self.bump();
                let type_name = self.expect_ident()?;
                Ok(Expr::NewObject { type_name })
            }
            Token::Keyword(Keyword::Me) => {
                self.bump();
                // `Me.Field` / `Me.Method(args)` / `Me.Range("A1")(1, 2)`
                self.parse_postfix_tail(Expr::Me)
            }
            Token::Op(Op::Dot) => {
                // ВАЖНО: запазваме водещата точка. Иначе `.Cells(...)` в `With`
                // блок става `Var("Cells")` и `postfix_from` не може да различи
                // With-relative от обикновен израз (губи се `.`).
                //
                // ВАЖНО 2: `.(...)` веднага след името е **With-relative
                // ИЗВИКВАНЕ** (`.Item("k")`), не индексиране. Затова го правим
                // `MemberCall { target: Var(".Item"), args }`. Ако го оставим на
                // `postfix_from`, той вижда водещата точка и прави `Index`
                // (защото `Var(".x")` се брои за callable) → интерпретаторът
                // гърми с "indexing a value that is not an array/object".
                self.bump();
                let member = self.expect_member_name()?;
                if self.is_op(Op::LParen) {
                    self.bump();
                    let mut args = Vec::new();
                    if !self.maybe_op(Op::RParen) {
                        loop {
                            args.push(self.parse_call_arg_here()?);
                            if !self.maybe_op(Op::Comma) {
                                break;
                            }
                        }
                        self.expect_op(Op::RParen)?;
                    }
                    return Ok(Expr::MemberCall {
                        target: Box::new(Expr::Var(format!(".{}", member))),
                        member,
                        args,
                    });
                }
                Ok(Expr::Var(format!(".{}", member)))
            }
            Token::Op(Op::LParen) => {
                self.bump();
                let e = self.parse_expr()?;
                self.expect_op(Op::RParen)?;
                Ok(Expr::Paren(Box::new(e)))
            }
            // `[A1]` ≡ `Range("A1")`; `[vbNewLine]` ≡ `vbNewLine` (глобална константа).
            Token::Op(Op::LBracket) => {
                self.bump();
                let mut inner = String::new();
                while !matches!(self.peek(), Token::Op(Op::RBracket) | Token::Eof) {
                    match self.peek().clone() {
                        Token::Ident(s) => inner.push_str(&s),
                        Token::Keyword(Keyword::Is) => inner.push_str("Is"),
                        Token::Int(n) => inner.push_str(&n.to_string()),
                        Token::Float(f) => inner.push_str(&f.to_string()),
                        Token::Op(Op::Colon) => inner.push(':'),
                        Token::Op(Op::Dot) => inner.push('.'),
                        Token::Op(Op::Minus) => inner.push('-'),
                        Token::Op(Op::Dollar) => inner.push('$'),
                        _ => {}
                    }
                    self.bump();
                }
                self.expect_op(Op::RBracket)?;
                let text = inner.trim().to_string();
                // Excel адрес (A1, $B$2, A1:B5) → Range(...)
                let looks_like_addr = !text.is_empty()
                    && text
                        .chars()
                        .all(|c| c.is_alphanumeric() || c == ':' || c == '$');
                if looks_like_addr && text.chars().any(|c| c.is_ascii_digit()) {
                    // `[A1]` → `Range("A1")`, после постфикси: `[A1].Activate`.
                    self.parse_postfix_tail(Expr::Call {
                        name: "Range".to_string(),
                        args: vec![Expr::Str(text)],
                    })
                } else {
                    // `[vbNewLine]` → `Var(vbNewLine)`
                    self.parse_postfix_tail(Expr::Var(text))
                }
            }
            // Ключова дума Not се обработва като унарен — но в някои контексти
            // VBA built-in function `Int`, `Fix`, `Len`, `Chr`, `Len`, `Val`,
            // `Asc`, `Abs`... могат да бъдат ключови думи в зависимост от
            // синтаксиса. За нашия минимализъм третираме низ от `Ident(...)`
            // и низ от `Keyword(...)(...)` като извикване.
            Token::Ident(name) => {
                self.bump();
                self.expr_after_name(name)
            }
            // Контекстни ключови думи като име на променлива:
            // `version = FileVersion()`, `Debug.Print version`.
            Token::Keyword(kw) if is_contextual_keyword(kw) => {
                self.bump();
                self.expr_after_name(keyword_as_name(kw).to_string())
            }
            // `Input$(n, #f)` / `Input(n, #f)` — `Input` е **ключова дума**
            // (заради `Input #n, …`), но като израз с `(` е функция и се
            // ползва в реален код: `txt = Input$(LOF(f), f)`.
            //
            // ⚠️ `Input` **без** `(` остава statement (не израз) — иначе
            // `Input #f, x` се обърква.
            Token::Keyword(Keyword::Input) => {
                let save = self.pos;
                self.bump(); // Input
                let mut name = String::from("Input");
                if self.is_op(Op::Dollar) {
                    self.bump();
                    name.push('$');
                }
                if !self.is_op(Op::LParen) {
                    self.pos = save;
                    return Err(VbaError::parse_at(
                        self.pos,
                        "Input without `(` is a statement, not an expression",
                    ));
                }
                self.expr_after_name(name)
            }
            t => Err(VbaError::parse_at(
                self.pos,
                format!("unexpected token in expression: {:?} (pos {})", t, self.pos),
            )),
        }
    }

    fn expr_after_name(&mut self, name: String) -> VbaResult<Expr> {
        if self.is_op(Op::LParen) {
            self.bump();
            let mut args = Vec::new();
            if !self.maybe_op(Op::RParen) {
                loop {
                    args.push(self.parse_call_arg_here()?);
                    if !self.maybe_op(Op::Comma) {
                        break;
                    }
                }
                self.expect_op(Op::RParen)?;
            }
            // ВАЖНО: `a(i)` е `Call{name, args}` (защото `a` може да е функция).
            // Но `a(i)(j)` / `a(i).Prop` изискват постфикси ВЪРХУ резултата —
            // иначе вторият `(j)` се губи и изразът свършва там.
            // Реален код: `result("data")("id")`, `Cells(1, 1).Value`.
            let base = Expr::Call { name, args };
            if self.is_op(Op::LParen) || self.is_op(Op::Dot) {
                return self.postfix_from(base);
            }
            Ok(base)
        } else {
            Ok(Expr::Var(name))
        }
    }

    fn peek_binop(&self) -> Option<(BinOp, u8)> {
        match self.peek() {
            // Нива по learn.microsoft.com (Operator precedence), от най-високо.
            // `Not` (3) и `^` (10) не са тук — те не са обикновени бинарни
            // оператори с лява асоциативност.
            Token::Keyword(Keyword::Xor) => Some((BinOp::Xor, 0)),
            Token::Keyword(Keyword::Or) => Some((BinOp::Or, 1)),
            Token::Keyword(Keyword::And) => Some((BinOp::And, 2)),
            Token::Op(Op::Eq) => Some((BinOp::Eq, 4)),
            Token::Op(Op::Ne) => Some((BinOp::Ne, 4)),
            Token::Op(Op::Lt) => Some((BinOp::Lt, 4)),
            Token::Op(Op::Le) => Some((BinOp::Le, 4)),
            Token::Op(Op::Gt) => Some((BinOp::Gt, 4)),
            Token::Op(Op::Ge) => Some((BinOp::Ge, 4)),
            Token::Keyword(Keyword::Is) => Some((BinOp::Is, 4)),
            // `Like` е в същата приоритетна група като сравненията.
            Token::Keyword(Keyword::Like) => Some((BinOp::Like, 4)),
            Token::Op(Op::Amp) => Some((BinOp::Concat, 5)),
            Token::Op(Op::Plus) => Some((BinOp::Add, 6)),
            Token::Op(Op::Minus) => Some((BinOp::Sub, 6)),
            Token::Keyword(Keyword::Mod) => Some((BinOp::Mod, 7)),
            Token::Op(Op::Backslash) => Some((BinOp::IntDiv, 8)),
            Token::Op(Op::Star) => Some((BinOp::Mul, 9)),
            Token::Op(Op::Slash) => Some((BinOp::Div, 9)),
            // `^` НЕ е тук: `parse_power` го обработва с дясна асоциативност
            // (`2 ^ 3 ^ 2` = 512, не 64). Ако се появи и тук, `parse_binary`
            // щеше да го вземе най-напред и да го направи ляво-асоциативен.
            _ => None,
        }
    }
}

/// Ниво на `Not` в приоритета — **между** сравненията (4) и `And` (2).
///
/// learn.microsoft.com (Operator precedence) слага `Not` в логическата
/// група, а не при унарните оператори. Затова `Not a = b` е `Not (a = b)`.
const NOT_BP: u8 = 3;

fn combine_binop(op: BinOp, left: Expr, right: Expr) -> Expr {
    Expr::Binary {
        op,
        left: Box::new(left),
        right: Box::new(right),
    }
}

/// Изчислява константен израз за Enum стойност от токени.
///
/// Поддържа това, което реалният VBA код ползва за Enum Init:
/// числа, отрицание, `+ - * / \ Mod`, скоби, `EnumName.Member` и вече
/// дефинирани членове на същия Enum (те са в `module.consts`).
///
/// Пълният изразителен парсер не се ползва нарочно: той зависи от
/// `&mut Parser` и от env; тук работим с чист `&[Token]` върху consts.
fn eval_enum_tokens(toks: &[Token], module: &Module) -> Option<i64> {
    if toks.is_empty() {
        return None;
    }
    let mut ev = EnumEval {
        toks,
        pos: 0,
        consts: &module.consts,
    };
    let v = ev.expr(0)?;
    // Трябва да сме изконсумирали всичко, иначе изразът не е константен.
    if ev.pos != toks.len() {
        return None;
    }
    Some(v)
}

struct EnumEval<'a> {
    toks: &'a [Token],
    pos: usize,
    consts: &'a [(String, VbaValue)],
}

impl<'a> EnumEval<'a> {
    fn peek(&self) -> Option<&Token> {
        self.toks.get(self.pos)
    }

    /// Минимален приоритетен climbing (като `parse_binary`).
    fn expr(&mut self, min_bp: u8) -> Option<i64> {
        let mut lhs = self.unary()?;
        loop {
            let (op, bp) = match self.peek() {
                Some(Token::Op(Op::Plus)) => ("+", 6),
                Some(Token::Op(Op::Minus)) => ("-", 6),
                Some(Token::Op(Op::Star)) => ("*", 9),
                Some(Token::Op(Op::Slash)) => ("/", 9),
                Some(Token::Op(Op::Backslash)) => ("\\", 8),
                Some(Token::Keyword(Keyword::Mod)) => ("%", 7),
                _ => break,
            };
            if bp < min_bp {
                break;
            }
            self.pos += 1;
            let rhs = self.expr(bp + 1)?;
            lhs = match op {
                "+" => lhs.checked_add(rhs)?,
                "-" => lhs.checked_sub(rhs)?,
                "*" => lhs.checked_mul(rhs)?,
                "/" => {
                    if rhs == 0 {
                        return None;
                    }
                    lhs / rhs
                }
                "\\" => {
                    if rhs == 0 {
                        return None;
                    }
                    lhs / rhs
                }
                "%" => {
                    if rhs == 0 {
                        return None;
                    }
                    lhs % rhs
                }
                _ => return None,
            };
        }
        Some(lhs)
    }

    fn unary(&mut self) -> Option<i64> {
        if matches!(self.peek(), Some(Token::Op(Op::Minus))) {
            self.pos += 1;
            return self.unary()?.checked_neg();
        }
        if matches!(self.peek(), Some(Token::Op(Op::Plus))) {
            self.pos += 1;
            return self.unary();
        }
        self.atom()
    }

    fn atom(&mut self) -> Option<i64> {
        match self.peek()?.clone() {
            Token::Int(n) => {
                self.pos += 1;
                Some(n)
            }
            Token::Float(f) => {
                self.pos += 1;
                Some(f as i64)
            }
            Token::Op(Op::LParen) => {
                self.pos += 1;
                let v = self.expr(0)?;
                if !matches!(self.peek(), Some(Token::Op(Op::RParen))) {
                    return None;
                }
                self.pos += 1;
                Some(v)
            }
            // `Base.X` или `Member` — вече дефинирани членове.
            Token::Ident(name) => {
                self.pos += 1;
                let mut full = name.to_lowercase();
                // `Enum.Member` — точка + име
                if matches!(self.peek(), Some(Token::Op(Op::Dot))) {
                    self.pos += 1;
                    if let Some(Token::Ident(m)) = self.peek().cloned() {
                        self.pos += 1;
                        full = format!("{}.{}", full, m.to_lowercase());
                    } else {
                        return None;
                    }
                }
                self.consts
                    .iter()
                    .find(|(n, _)| n.to_lowercase() == full)
                    .and_then(|(_, v)| v.as_int())
            }
            _ => None,
        }
    }
}

/// Превръща `With`-relative израз (`.font.Bold`, `.Range(..).EntireRow.Delete`,
/// `.Fields(j).Value`) в низов member път. `None`, ако изразът не започва с
/// `.` (не е `With`-relative).
fn expr_to_member_path(e: &Expr) -> Option<String> {
    match e {
        Expr::Var(n) => n.strip_prefix('.').map(|s| s.to_string()),
        Expr::Member { target, member } => {
            expr_to_member_path(target).map(|p| format!("{}.{}", p, member))
        }
        Expr::MemberCall {
            target,
            member,
            args,
        } => {
            let base = expr_to_member_path(target)?;
            let arg_strs: Vec<String> = args.iter().map(expr_to_arg_token).collect();
            Some(format!("{}.{}({})", base, member, arg_strs.join(",")))
        }
        Expr::Index { target, index } => {
            let idx_strs: Vec<String> = index.iter().map(expr_to_arg_token).collect();
            match target.as_ref() {
                // `.Cells(1, 1)` — `Index` върху With-relative `Var(".Cells")`
                Expr::Var(n) if n.starts_with('.') => {
                    let base = n.strip_prefix('.')?;
                    Some(format!("{}({})", base, idx_strs.join(",")))
                }
                // `.a.b(i)` — индекс върху `.a.b(...)`
                Expr::Member { target: t2, member } if expr_to_member_path(t2).is_some() => {
                    let base = expr_to_member_path(t2)?;
                    Some(format!("{}.{}({})", base, member, idx_strs.join(",")))
                }
                _ => None,
            }
        }
        _ => None,
    }
}

/// Превръща израз от вида `[A1].Activate`, `[A1].Value` в member път
/// `Range("A1").Activate`, за да може да се изпълни като `WithExprStmt`.
fn expr_to_index_member_path(e: &Expr) -> Option<String> {
    match e {
        Expr::Member { target, member } => match target.as_ref() {
            Expr::Call { name, args } if name.eq_ignore_ascii_case("Range") => {
                let arg = args.first().map(expr_to_arg_token).unwrap_or_default();
                Some(format!("Range({}).{}", arg, member))
            }
            _ => None,
        },
        Expr::Index { target, index } => match target.as_ref() {
            Expr::Call { name, args } if name.eq_ignore_ascii_case("Range") => {
                let arg = args.first().map(expr_to_arg_token).unwrap_or_default();
                let idx: Vec<String> = index.iter().map(expr_to_arg_token).collect();
                Some(format!("Range({})({})", arg, idx.join(",")))
            }
            _ => None,
        },
        _ => None,
    }
}

/// Сериализира израз в token-форма, която `parse_literal_token` разбира.
/// Непознатите изрази стават `?` (= `Empty`).
fn expr_to_arg_token(e: &Expr) -> String {
    match e {
        Expr::Str(s) => format!("\"{}\"", s),
        Expr::Int(n) => n.to_string(),
        Expr::Float(f) => f.to_string(),
        Expr::Bool(b) => {
            if *b {
                "True".to_string()
            } else {
                "False".to_string()
            }
        }
        Expr::Var(n) => n.clone(),
        _ => "?".to_string(),
    }
}

/// Извлича `VB_Name` от Attribute ред.
/// VBA keyword → оригиналното му име (lowercase), за да може да се ползва
/// като член на обект: `ws.Cells(...).Select`.
fn keyword_as_name(kw: Keyword) -> &'static str {
    for (name, k) in crate::lexer::KEYWORDS {
        if *k == kw {
            return name;
        }
    }
    "?"
}

/// Ключови думи, които VBA приема и като **имена** (contextual keywords).
///
/// * `Version` — в VBE го виждаме като `Keyword` (от `VERSION 1.0 CLASS` реда),
///   но в реален код се ползва като обикновена променлива:
///
///   ```vb
///   Public Function Problem() As String
///       Dim version As Long          ' ← modSchema.bas:29
///       version = FileVersion()
///   ```
///
/// * `Step` — ключова е само в `For i = 1 To n Step s`. Като име се среща:
///
///   ```vb
///   Private Function Migrate(ByVal fromVersion As Long) As String
///       Dim step As Long             ' ← modSchema.bas:52
///   ```
///
/// Резервираните думи (`If`, `For`, `Sub`, ...) НЕ са тук — там `Dim If As Long`
/// е грешка и в самия VBA.
fn is_contextual_keyword(kw: Keyword) -> bool {
    matches!(kw, Keyword::Version | Keyword::Step)
}

/// `line` вече НЕ съдържа `Attribute` (изконсумиран е преди това).
/// Очакван вид: `[Ident("VB_Name"), Op(Eq), Str("clsUser")]`.
fn extract_vb_name(line: &[Token]) -> Option<String> {
    if line.len() < 3 {
        return None;
    }
    let is_vb_name = matches!(&line[0], Token::Ident(s) if s.eq_ignore_ascii_case("VB_Name"));
    if !is_vb_name {
        return None;
    }
    if !matches!(line.get(1), Some(Token::Op(Op::Eq))) {
        return None;
    }
    if let Some(Token::Str(name)) = line.get(2) {
        return Some(name.clone());
    }
    None
}

/// Публична входна точка: source → AST.
pub fn parse(src: &str) -> VbaResult<Module> {
    let tokens = crate::lexer::tokenize(src)?;
    let mut p = Parser::new(tokens);
    p.parse_module()
}
