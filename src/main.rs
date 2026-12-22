//! CLI entry point for vba-emulator.
//!
//! Usage:
//!   vba-emulator <file.vba> [procedure]     — run (`Main` by default)
//!   vba-emulator --lint <file.vba>          — CHECK ONLY (no execution)
//!   vba-emulator --lint --strict <file.vba> — check; exit 1 on warnings too
//!
//! File system access:
//!   --sandbox               default — all file I/O is confined to
//!                           %TEMP%\vba_sandbox (safe for untrusted code)
//!   --sandbox <dir>         same, but with a chosen directory
//!   --sandbox off           full access to the file system — required to
//!                           develop standalone VBA applications that read
//!                           and write real files
//!   --sandbox=<value>       same three forms in one token
//!
//! `--lint` is the **pre-flight check before injecting into Excel**: it reports
//! errors a real Excel would raise (compile/runtime) without running anything.
//!
//! Example:
//!   cargo run -- examples/01-basics/hello.vba
//!   cargo run -- examples/01-basics/hello.vba Compute
//!   cargo run -- --lint examples/01-basics/hello.vba
//!   cargo run -- --sandbox off app.vba Main

use std::env;
use std::fs;
use std::path::PathBuf;
use std::process::ExitCode;

use vba_emulator::Interp;

/// Какъв достъп до файловата система да има програмата.
///
/// Стойността по подразбиране е `Confined` — сигурното. Трябва **явно** да
/// поискаш `--sandbox off`, за да излезеш от пясъчника. Това е нарочно:
/// случайно изпуснат флаг не може да даде на непознат код достъп до диска.
#[derive(Debug, Clone, PartialEq)]
enum Sandbox {
    /// Ограничен режим. `None` = `%TEMP%\vba_sandbox`.
    Confined(Option<PathBuf>),
    /// Пълен достъп (`--sandbox off`).
    Off,
}

impl Default for Sandbox {
    fn default() -> Self {
        Sandbox::Confined(None)
    }
}

/// Резултат от парсването на аргументите.
struct Args {
    file: String,
    procedure: String,
    sandbox: Sandbox,
    /// `--allow-shell`: `Shell`/`ShellWait` може да стартира процеси.
    ///
    /// Отделно решение от `--sandbox`: файловият достъп и изпълнението на
    /// процеси са различни рискове. По подразбиране **изключено**.
    allow_shell: bool,
    lint: bool,
    strict: bool,
}

fn parse_sandbox_value(v: &str) -> Result<Sandbox, String> {
    let v = v.trim();
    if v.eq_ignore_ascii_case("off") || v.eq_ignore_ascii_case("none") {
        Ok(Sandbox::Off)
    } else if v.is_empty() {
        Err("--sandbox needs a value: off or <dir>".to_string())
    } else {
        Ok(Sandbox::Confined(Some(PathBuf::from(v))))
    }
}

fn print_usage() {
    eprintln!("vba-emulator {}", env!("CARGO_PKG_VERSION"));
    eprintln!();
    eprintln!("Usage: vba-emulator [options] <file.vba> [procedure]");
    eprintln!("       vba-emulator --lint [--strict] <file.vba>    (check only)");
    eprintln!();
    eprintln!("File system:");
    eprintln!("  --sandbox           confine file I/O to %TEMP%\\vba_sandbox (default)");
    eprintln!("  --sandbox <dir>     confine file I/O to <dir>");
    eprintln!("  --sandbox off       full file system access (standalone apps)");
    eprintln!();
    eprintln!("Processes:");
    eprintln!("  --allow-shell       let Shell/ShellWait run programs (default: off,");
    eprintln!("                      they return 0 and run nothing)");
    eprintln!();
    eprintln!("Other:");
    eprintln!("  --version, -V       print the version and exit");
    eprintln!("  --help, -h          print this message");
}

/// `--version` / `-V`: print the version straight from Cargo.toml.
fn print_version() {
    println!("vba-emulator {}", env!("CARGO_PKG_VERSION"));
}

/// Парсва аргументите ръчно (без зависимост — проектът няма нито една).
///
/// `--sandbox` може да е в три форми:
///   `--sandbox off`        (следващ аргумент)
///   `--sandbox <dir>`      (следващ аргумент)
///   `--sandbox=off` / `--sandbox=<dir>` (един токен)
fn parse_args(raw: &[String]) -> Result<Args, String> {
    let mut sandbox = Sandbox::default();
    let mut allow_shell = false;
    let mut lint = false;
    let mut strict = false;
    let mut positional: Vec<String> = Vec::new();

    let mut i = 0;
    while i < raw.len() {
        let a = raw[i].as_str();
        match a {
            "--lint" => lint = true,
            "--strict" => strict = true,
            "--allow-shell" => allow_shell = true,
            "--sandbox" => {
                let Some(next) = raw.get(i + 1) else {
                    return Err("--sandbox needs a value: off or <dir>".to_string());
                };
                sandbox = parse_sandbox_value(next)?;
                i += 1; // консумираме стойността
            }
            _ if a.starts_with("--sandbox=") => {
                let v = a.strip_prefix("--sandbox=").unwrap_or("");
                sandbox = parse_sandbox_value(v)?;
            }
            _ if a.starts_with("--") => {
                return Err(format!("unknown option: {}", a));
            }
            _ => positional.push(a.to_string()),
        }
        i += 1;
    }

    let Some(file) = positional.first().cloned() else {
        return Err("missing <file.vba>".to_string());
    };
    if positional.len() > 2 {
        return Err(format!(
            "too many arguments: expected <file.vba> [procedure], got {}",
            positional.len()
        ));
    }
    let procedure = positional
        .get(1)
        .cloned()
        .unwrap_or_else(|| "Main".to_string());

    Ok(Args {
        file,
        procedure,
        sandbox,
        allow_shell,
        lint,
        strict,
    })
}

fn main() -> ExitCode {
    let raw: Vec<String> = env::args().skip(1).collect();
    if raw.is_empty() {
        print_usage();
        return ExitCode::from(2);
    }
    if raw.iter().any(|a| a == "--version" || a == "-V") {
        print_version();
        return ExitCode::SUCCESS;
    }
    if raw.iter().any(|a| a == "--help" || a == "-h") {
        print_usage();
        return ExitCode::SUCCESS;
    }

    let args = match parse_args(&raw) {
        Ok(a) => a,
        Err(msg) => {
            eprintln!("Error: {}", msg);
            print_usage();
            return ExitCode::from(2);
        }
    };

    if args.lint {
        return lint_file(&args.file, args.strict);
    }

    let src = match fs::read_to_string(&args.file) {
        Ok(s) => s,
        Err(e) => {
            eprintln!("Cannot read {}: {}", args.file, e);
            return ExitCode::from(1);
        }
    };

    // Двете конструкции се различават само по таблицата с файлове.
    let mut interp = match &args.sandbox {
        Sandbox::Confined(Some(dir)) => Interp::with_sandbox(dir),
        Sandbox::Confined(None) => Interp::new(),
        Sandbox::Off => {
            // `--sandbox off`: началната директория е папката на .vba файла,
            // за да работи `Open "data.txt"` спрямо нея — както в Excel, където
            // `CurDir` е папката на workbook-а. Това е най-малко изненадващото
            // поведение за самостоятелно приложение.
            let dir = PathBuf::from(&args.file)
                .parent()
                .filter(|p| !p.as_os_str().is_empty())
                .map(|p| p.to_path_buf())
                .unwrap_or_else(|| std::env::current_dir().unwrap_or_default());
            // КАНОНИЗИРАМЕ. Без това `app.vba` дава родител `""` →
            // `current_dir()` на процеса, а относителен път като
            // `scripts/_demo/app.vba` дава `scripts/_demo` — относителен,
            // който `Command::current_dir` после тълкува спрямо CWD на
            // детето, което е различно. Резултатът беше, че `ShellWait
            // "cmd /c type data.txt"` не намира файла до модула.
            let dir = std::fs::canonicalize(&dir).unwrap_or(dir);
            Interp::unrestricted(dir)
        }
    };
    if args.allow_shell {
        interp = interp.allow_shell();
    }

    if let Err(e) = interp.load(&src) {
        eprintln!("Parse error: {}", e);
        return ExitCode::from(1);
    }
    match interp.call(&args.procedure, &[]) {
        Ok(ret) => {
            for line in interp.output.borrow().lines.iter() {
                println!("{}", line);
            }
            // If the procedure is a `Function` and returns a value, print it.
            // This makes `RunProbe() As String` emit its result on stdout, so the
            // output can be diffed directly against real Excel.
            // `Empty` (a Sub) is skipped so it does not pollute the output.
            if !matches!(ret, vba_emulator::value::VbaValue::Empty) {
                let text = format!("{}", ret);
                if !text.is_empty() {
                    print!("{}", text);
                    if !text.ends_with('\n') {
                        println!();
                    }
                }
            }
            ExitCode::SUCCESS
        }

        Err(e) => {
            eprintln!("Runtime error: {}", e);
            ExitCode::from(1)
        }
    }
}

/// `--lint`: parse the file and run every rule from `lint`.
///
/// Output: one line per issue. Exit code:
/// - `0` — no errors (warnings are allowed);
/// - `1` — there is an `ERROR` (Excel would refuse it) or, with `--strict`,
///   also a warning.
fn lint_file(file: &str, strict: bool) -> ExitCode {
    let src = match fs::read_to_string(file) {
        Ok(s) => s,
        Err(e) => {
            eprintln!("Cannot read {}: {}", file, e);
            return ExitCode::from(2);
        }
    };
    // ── 1. TEXT-level checks (they work even when parsing fails) ───────
    // L3/L9/L10 make the parser fail, so they must be caught BEFORE it, to
    // report the precise rule instead of a generic parse error.
    let mut issues = vba_emulator::lint::lint_source(&src);

    // ── 2. Parse ──────────────────────────────────────────────────────
    let module = match vba_emulator::parser::parse(&src) {
        Ok(m) => m,
        Err(e) => {
            if issues.is_empty() {
                println!("ERROR PARSE: {}", e);
                return ExitCode::from(1);
            }
            // Text rules found something — show them plus the parse error.
            for issue in &issues {
                println!("{}", issue);
            }
            println!("ERROR PARSE: {}", e);
            return ExitCode::from(1);
        }
    };

    // ── 3. AST-based checks ───────────────────────────────────────────
    issues.extend(vba_emulator::lint::lint(&module, &src));
    if let Some(w) = vba_emulator::lint::missing_option_explicit(&module, &src) {
        issues.push(w);
    }
    issues.sort_by(|a, b| a.line.cmp(&b.line).then(a.code.cmp(&b.code)));
    issues.dedup_by(|a, b| a.code == b.code && a.line == b.line);
    if issues.is_empty() {
        println!("OK: no issues found");
    } else {
        for issue in &issues {
            println!("{}", issue);
        }
    }
    let has_err = vba_emulator::lint::has_errors(&issues);
    if has_err || (strict && !issues.is_empty()) {
        ExitCode::from(1)
    } else {
        ExitCode::SUCCESS
    }
}
