//! Грешки на интерпретатора.
//!
//! Една обща грешка за всичко (лексер → парсер → изпълнение), с позиция когато
//! има. Ползваме собствен тип вместо `anyhow`, за да няма зависимости и за да
//! може тестовете да проверяват вариантите.

use std::fmt;

#[derive(Debug, Clone, PartialEq)]
pub enum VbaErrorKind {
    /// Неочакван символ/токен при лексиране.
    Lexer,
    /// Синтактична грешка.
    Parse,
    /// Грешка при изпълнение (недефинирана променлива, деление на нула и т.н.).
    Runtime,
}

#[derive(Debug, Clone, PartialEq)]
pub struct VbaError {
    pub kind: VbaErrorKind,
    /// Позиция 1-базирана: ред и колона.
    pub line: usize,
    pub col: usize,
    pub message: String,
    /// **Индекс на токена** (0-базиран), когато знаем къде точно е грешката.
    ///
    /// `parse`/`lexer` не винаги знаят реда/колоната, но ВИНАГИ знаят
    /// позицията в потока от токени. Затова ползваме това като надежден
    /// източник за диагностика: `examples/parse_report.rs` превежда индекса
    /// до ред чрез `lexer::tokenize`. (Ред идва и без пряко броене: всеки
    /// `Token::Newline` е един ред.)
    pub token: Option<usize>,
}

impl VbaError {
    pub fn lexer(line: usize, col: usize, msg: impl Into<String>) -> Self {
        VbaError {
            kind: VbaErrorKind::Lexer,
            line,
            col,
            message: msg.into(),
            token: None,
        }
    }
    pub fn parse(line: usize, col: usize, msg: impl Into<String>) -> Self {
        VbaError {
            kind: VbaErrorKind::Parse,
            line,
            col,
            message: msg.into(),
            token: None,
        }
    }
    /// Синтактична грешка на **индекс на токен** (0-базиран). Редът се
    /// изчислява от `Newline` токените до този индекс.
    pub fn parse_at(token: usize, msg: impl Into<String>) -> Self {
        VbaError {
            kind: VbaErrorKind::Parse,
            line: 0,
            col: 0,
            message: msg.into(),
            token: Some(token),
        }
    }
    /// Добавя индекса на токена (ако още не е зададен) — за грешки, които
    /// излизат от подпарсери и се връщат нагоре.
    pub fn with_token(mut self, token: usize) -> Self {
        if self.token.is_none() {
            self.token = Some(token);
        }
        self
    }
    pub fn runtime(msg: impl Into<String>) -> Self {
        VbaError {
            kind: VbaErrorKind::Runtime,
            line: 0,
            col: 0,
            message: msg.into(),
            token: None,
        }
    }
}

impl fmt::Display for VbaError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        if self.line > 0 {
            write!(
                f,
                "[{:?} {}:{}] {}",
                self.kind, self.line, self.col, self.message
            )
        } else {
            write!(f, "[{:?}] {}", self.kind, self.message)
        }
    }
}

impl std::error::Error for VbaError {}

pub type VbaResult<T> = Result<T, VbaError>;
