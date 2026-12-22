//! vba-emulator — минимален интерпретатор на VBA за тестване на алгоритмичен
//! VBA код без Excel.
//!
//! Архитектура (всяка част е отделен модул, за да е лесно разширяема):
//!
//! - [`lexer`]    — превръща текста в токени (`Token`).
//! - [`ast`]      — абстрактно синтактично дърво (независимо от интерпретатора).
//! - [`parser`]   — токени → AST (рекурсивен descent).
//! - [`value`]    — VBA стойности (`Empty`, `Null`, `Nothing`, `Long`, `String`...).
//! - [`env`]      — обхват/енвайрънмънт и таблица на процедурите.
//! - [`builtins`] — **регистър** на вградените функции (добавяш нова с 1 ред).
//! - [`objects`]  — **регистър** на обектите (Range, Cells...), разширяем без
//!                  промяна в интерпретатора.
//! - [`interp`]   — изпълнение на AST.
//!
//! Основен вход: [`run_source`] — парсва и изпълнява подадения VBA код.

pub mod ast;
pub mod builtins;
pub mod date;
pub mod env;
pub mod error;
pub mod excel;
pub mod extract;
pub mod files;
pub mod interp;
pub mod lexer;
pub mod lint;
pub mod objects;
pub mod parser;
pub mod shell;
pub mod value;

pub use env::{Env, Procedure, ProcedureTable};
pub use error::{VbaError, VbaResult};
pub use interp::{run_source, Interp};
pub use value::VbaValue;

/// Изпълнява цял VBA source (един или повече `Sub`/`Function`) и после
/// вика посочената процедура без аргументи.
pub fn run_procedure(source: &str, procedure: &str) -> VbaResult<()> {
    let mut interp = Interp::new();
    interp.load(source)?;
    interp.call(procedure, &[])?;
    Ok(())
}
