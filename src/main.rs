//! CLI entry point for vba-emulator.
//!
//! Usage:
//!   vba-emulator <file.vba> [procedure [args...]]  — run (`Main` by default)
//!   vba-emulator a.bas b.cls main.bas              — several modules, one project
//!   vba-emulator --project <dir> [procedure]       — every .bas/.cls in <dir>
//!   vba-emulator --lint <file...>                  — CHECK ONLY (no execution)
//!   vba-emulator --lint --strict <file...>         — check; exit 1 on warnings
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
//!   cargo run -- --sandbox off src/modRates.bas src/modFifo.bas tests.bas RunAll

use std::env;
use std::fs;
use std::path::{Path, PathBuf};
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
    /// Един или повече `.bas`/`.cls` файлове. Вторият и следващите се зареждат
    /// като **други модули на същия проект** (`Interp::load_project`) — както
    /// в Excel един VBAProject може да има много модули. Без това всеки
    /// `.cls` трябваше да се конкатенира на ръка и класовете не можеха да
    /// викат модулни функции.
    files: Vec<String>,
    procedure: String,
    /// Аргументи, подавани на процедурата като низове.
    ///
    /// CLI няма VBA еквивалент (в Excel `Application.Run "Proc", "a", 1`),
    /// затова семантиката е най-простата полезна: всеки аргумент става
    /// `String` и се подава позиционно.
    proc_args: Vec<String>,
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
    eprintln!("Usage: vba-emulator [options] <file.bas|file.cls>... [procedure [args...]]");
    eprintln!("       vba-emulator --project <dir> [procedure [args...]]");
    eprintln!("       vba-emulator --lint [--strict] <file...>    (check only)");
    eprintln!();
    eprintln!("Modules:");
    eprintln!("  Every file after the first is a SEPARATE module of the same project");
    eprintln!("  (like a VBAProject in Excel). Each may start with");
    eprintln!("  `Attribute VB_Name = \"...\"`; `.cls` files are class modules.");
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
///
/// **Позиционните аргументи** (B09/B10):
///   * `--lint` → всички са файлове за проверка;
///   * иначе → първият е файл, следващите **докато съществуват като файл**
///     са допълнителни модули на проекта, а после: процедура + нейните
///     аргументи. Така `file.vba RunCsv extra` (процедура с аргумент) работи
///     И `a.bas b.bas main.bas RunAll x y` също.
///
/// Първият позиционен аргумент винаги е файл — това е и проверката, че
/// потребителят не е сбъркал реда на флаговете.
fn parse_args(raw: &[String]) -> Result<Args, String> {
    let mut sandbox = Sandbox::default();
    let mut allow_shell = false;
    let mut lint = false;
    let mut strict = false;
    let mut project_dir: Option<String> = None;
    let mut positional: Vec<String> = Vec::new();

    let mut i = 0;
    while i < raw.len() {
        let a = raw[i].as_str();
        match a {
            "--lint" => lint = true,
            "--strict" => strict = true,
            "--allow-shell" => allow_shell = true,
            "--project" => {
                let Some(next) = raw.get(i + 1) else {
                    return Err("--project needs a directory".to_string());
                };
                project_dir = Some(next.clone());
                i += 1; // консумираме стойността
            }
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
            _ if a.starts_with("--project=") => {
                let v = a.strip_prefix("--project=").unwrap_or("");
                if v.trim().is_empty() {
                    return Err("--project needs a directory".to_string());
                }
                project_dir = Some(v.to_string());
            }
            _ if a.starts_with("--") => {
                return Err(format!("unknown option: {}", a));
            }
            _ => positional.push(a.to_string()),
        }
        i += 1;
    }

    // `--project <dir>` → всички .bas/.cls файлове в папката (сортирани).
    //
    // Позиционните аргументи при `--project` НЕ са файлове — те са име на
    // процедура + нейните аргументи (`--project src/ RunCsv 2024`). Преди
    // всеки позиционен аргумент се отхвърляше като „file argument“, значи
    // при `--project` можеше да се пусне само `Main` (B14).
    let mut project_rest: Vec<String> = Vec::new();
    let files: Vec<String> = if let Some(dir) = &project_dir {
        project_rest = positional.clone();
        let mut found: Vec<String> = Vec::new();
        let rd = fs::read_dir(dir).map_err(|e| format!("--project {}: {}", dir, e))?;
        for entry in rd.flatten() {
            let p = entry.path();
            let ext = p
                .extension()
                .and_then(|s| s.to_str())
                .unwrap_or("")
                .to_lowercase();
            // `.vba` е разширението на самите тестови файлове на емулатора —
            // без него `--project dir/` не вижда `r14-project-with-procedure.vba`
            // и отказва с „no .bas/.cls files found“.
            if ext == "bas" || ext == "cls" || ext == "vba" {
                found.push(p.to_string_lossy().to_string());
            }
        }
        found.sort();
        if found.is_empty() {
            return Err(format!("--project {}: no .bas/.cls/.vba files found", dir));
        }
        found
    } else {
        positional.clone()
    };

    if files.is_empty() {
        return Err("missing <file.vba>".to_string());
    }

    if lint {
        // `--lint` приема много файлове — всеки независимо.
        return Ok(Args {
            files,
            procedure: "Main".to_string(),
            proc_args: Vec::new(),
            sandbox,
            allow_shell,
            lint,
            strict,
        });
    }

    // Първият позиционен аргумент е файлът; следващите — модули, докато
    // съществуват като файлове. Останалото е процедура + аргументи.
    //
    // `--project`: всички намерени файлове са модули; процедурата идва след
    // името ѝ (`--project dir/ RunAll x`) или е `Main` по подразбиране.
    let mut n_files = 1;
    if project_dir.is_none() {
        while n_files < files.len() && Path::new(&files[n_files]).is_file() {
            n_files += 1;
        }
    } else {
        n_files = files.len();
    }
    let files = files[..n_files].to_vec();
    // При `--project` процедурата идва от позиционните аргументи (не от файлове).
    let rest: Vec<String> = if project_dir.is_some() {
        project_rest
    } else {
        positional.iter().skip(n_files).cloned().collect()
    };
    let procedure = rest.first().cloned().unwrap_or_else(|| "Main".to_string());
    let proc_args: Vec<String> = rest.iter().skip(1).cloned().collect();

    Ok(Args {
        files,
        procedure,
        proc_args,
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
        return lint_files(&args.files, args.strict);
    }

    // Всички файлове се четат и залепват в един проект, после се разделят по
    // `Attribute VB_Name` (`Interp::load_project`). Така `.cls` модулът
    // остава клас, а `.bas` модулите стават глобални — както в Excel.
    let mut project = String::new();
    for f in &args.files {
        let src = match fs::read_to_string(f) {
            Ok(s) => s,
            Err(e) => {
                eprintln!("Cannot read {}: {}", f, e);
                return ExitCode::from(1);
            }
        };
        if !project.is_empty() && !project.ends_with('\n') {
            project.push('\n');
        }
        project.push_str(&src);
        if !project.ends_with('\n') {
            project.push('\n');
        }
    }
    let first = &args.files[0];

    // Двете конструкции се различават само по таблицата с файлове.
    let mut interp = match &args.sandbox {
        Sandbox::Confined(Some(dir)) => Interp::with_sandbox(dir),
        Sandbox::Confined(None) => Interp::new(),
        Sandbox::Off => {
            // `--sandbox off`: началната директория е папката на .vba файла,
            // за да работи `Open "data.txt"` спрямо нея — както в Excel, където
            // `CurDir` е папката на workbook-а. Това е най-малко изненадващото
            // поведение за самостоятелно приложение.
            let dir = PathBuf::from(first)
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

    if let Err(e) = interp.load_project(&project) {
        eprintln!("Parse error: {}", e);
        return ExitCode::from(1);
    }
    // Аргументите от CLI стават низове (VBA `Application.Run` приема Variant).
    let call_args: Vec<vba_emulator::value::VbaValue> = args
        .proc_args
        .iter()
        .map(|s| vba_emulator::value::VbaValue::Str(s.clone()))
        .collect();
    let result = interp.call(&args.procedure, &call_args);

    // ------------------------------------------------------------------
    // `Debug.Print` изходът се показва ВИНАГИ — и когато е имало грешка.
    // ------------------------------------------------------------------
    //
    // Excel: Immediate window пази всичко отпечатано до грешката. Преди
    // тук редовете се печатаха само при успех, значи при грешка цялата
    // диагностика изчезваше (`line 1`, `line 2` → само „division by zero“).
    for line in interp.output.borrow().lines.iter() {
        println!("{}", line);
    }
    // Последният „отворен“ ред (`Debug.Print "x";` без нов ред).
    {
        let pending = std::mem::take(&mut interp.output.borrow_mut().pending);
        if !pending.is_empty() {
            println!("{}", pending);
        }
    }

    match result {
        Ok(ret) => {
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

/// `--lint`: parse the files and run every rule from `lint`.
///
/// Exit code:
/// - `0` — no errors (warnings are allowed);
/// - `1` — there is an `ERROR` (Excel would refuse it) or, with `--strict`,
///   also a warning;
/// - `2` — a file cannot be read.
///
/// **Няколко файла** (`--lint a.bas b.cls`) се проверяват независимо, в
/// реда на аргументите. Всяка грешка се предхожда от името на файла, за да
/// се вижда кой модул е проблемът (`<file>: ERROR L2 (line 5): …`). Ако
/// файловете са `.bas`/`.cls` от един проект, **дублираните имена на
/// процедури между тях** се отчитат като грешка (Excel: `Ambiguous name
/// detected`) — линтър върху един файл не може да ги види.
fn lint_files(files: &[String], strict: bool) -> ExitCode {
    let mut any_err = false;
    let mut any_issue = false;

    // **R23** (T212, 2026-12-24): L13 трябва да вижда процедурите от **другите**
    // модули на същия проект. `--lint` проверява файл по файл, значи без това
    // `Victim(1)` при `Victim` в `modA.bas` минаваше без нито един ред — а
    // Excel дава *Argument not optional*. Първо се парсват всички файлове и се
    // събира един общ списък с процедури; после всеки файл се проверява с него.
    let mut project_procs: Vec<vba_emulator::ast::ProcedureDef> = Vec::new();
    if files.len() > 1 {
        for f in files {
            let src = match fs::read_to_string(f) {
                Ok(s) => s,
                Err(e) => {
                    eprintln!("Cannot read {}: {}", f, e);
                    return ExitCode::from(2);
                }
            };
            if let Ok(m) = vba_emulator::parser::parse(&src) {
                for p in &m.procedures {
                    if p.name != vba_emulator::parser::MODULE_FIELD_MARKER {
                        project_procs.push(p.clone());
                    }
                }
            }
        }
    }

    // (file, proc name lowercase, kind) — за проверка на дубликати.
    //
    // ⚠️ Видът е част от ключа: `Property Get Total` в един файл и
    // `Property Let Total` в друг не са дубликат (B13).
    let mut seen: Vec<(String, String, vba_emulator::ast::ProcedureKind)> = Vec::new();
    let mut dup_reported = false;

    for (idx, file) in files.iter().enumerate() {
        if files.len() > 1 {
            println!("== {} ==", file);
        }
        let src = match fs::read_to_string(file) {
            Ok(s) => s,
            Err(e) => {
                eprintln!("Cannot read {}: {}", file, e);
                return ExitCode::from(2);
            }
        };
        let (issues, module) = lint_one(&src, &project_procs, idx, files);
        if !issues.is_empty() {
            any_issue = true;
        }
        if vba_emulator::lint::has_errors(&issues) {
            any_err = true;
        }
        for issue in &issues {
            // **R25** (T212, 2026-12-24): префиксът беше `file: ` ПРЕДИ нивото,
            // значи `grep -E '^ERROR'` не виждаше нищо при няколко файла.
            // Сега редът ВИНАГИ започва с нивото; при няколко файла името е в
            // края като `  < file`. Така `grep '^ERROR'` работи винаги, а
            // `grep -o 'line [0-9]*'` и т.н. продължават да работят.
            if files.len() > 1 {
                println!("{}  < {}", issue, file);
            } else {
                println!("{}", issue);
            }
        }

        // Дубликати на процедури между модулите на един проект.
        //
        // ⚠️ Само когато файловете наистина са части от **един** проект.
        // Два независими `.vba` файла (r02 и r06 в тестовете) и двата имат
        // `Sub Main` — това не е грешка, защото се пускат поотделно.
        // Проектът се разпознава по `Attribute VB_Name` / `VERSION 1.0 CLASS`
        // — значи файл с такъв ред е модул, а без такъв — самостоятелна
        // програма.
        let is_project = files.iter().any(|f| {
            fs::read_to_string(f)
                .map(|s| {
                    let l = s.to_lowercase();
                    l.contains("attribute vb_name") || l.contains("version 1.0 class")
                })
                .unwrap_or(false)
        });
        if let (Some(module), true) = (module, is_project) {
            for p in &module.procedures {
                let lower = p.name.to_lowercase();
                if p.name == vba_emulator::parser::MODULE_FIELD_MARKER {
                    continue;
                }
                if let Some((other_file, _, _)) =
                    seen.iter().find(|(_, l, k)| *l == lower && *k == p.kind)
                {
                    println!(
                        "ERROR L12: `{}` is declared in both `{}` and `{}` - \
                         Excel says \"Ambiguous name detected\". Rename one of them.",
                        p.name, other_file, file
                    );
                    any_err = true;
                    dup_reported = true;
                } else {
                    seen.push((file.clone(), lower, p.kind));
                }
            }
        } else if !dup_reported {
            // Parse error → не можем да сравним имената; това е нормално.
        }
        if files.len() > 1 {
            println!();
        }
    }

    let _ = any_issue;
    if any_err || (strict && any_issue) {
        ExitCode::from(1)
    } else {
        ExitCode::SUCCESS
    }
}

/// Една проверка: текстови правила + parse + AST правила. `None` при parse
/// грешка (тогава грешката вече е отпечатана като issue).
///
/// `procs` е списъкът с процедури от **целия проект** (всички подадени файлове),
/// `idx` — кой файл се проверява. L13 получава само процедурите от **другите**
/// модули: локалните печелят, а иначе `Victim` от `modA.bas` би останал
/// невидим при проверка на `modB.bas` (**R23**).
fn lint_one(
    src: &str,
    procs: &[vba_emulator::ast::ProcedureDef],
    idx: usize,
    files: &[String],
) -> (
    Vec<vba_emulator::lint::Issue>,
    Option<vba_emulator::ast::Module>,
) {
    // ── 1. TEXT-level checks (they work even when parsing fails) ───────
    // L3/L9/L10 make the parser fail, so they must be caught BEFORE it, to
    // report the precise rule instead of a generic parse error.
    let mut issues = vba_emulator::lint::lint_source(src);
    // **UTF-8 BOM** (T212, 2026-12-25): `Set-Content -Encoding utf8` в
    // PowerShell 5.1 го добавя. Excel го приема, но нашият лексер вижда
    // `\u{feff}` като част от първото име — затова се отчита ЯВНО, вместо да
    // се обърка парсерът (или, преди 1.0.8, линтерът да паникне).
    if src.starts_with('\u{feff}') {
        issues.push(vba_emulator::lint::Issue {
            code: "BOM",
            severity: vba_emulator::lint::Severity::Error,
            line: 1,
            message: "the file starts with a UTF-8 BOM (EF BB BF). VBA modules must not: \
                      Excel and this emulator would read the BOM as part of the first name. \
                      Save as UTF-8 **without** BOM (PowerShell 5.1 `Set-Content -Encoding utf8` \
                      adds one - use -Encoding utf8NoBOM or the editor)."
                .to_string(),
        });
    }
    // ── 2. Parse ──────────────────────────────────────────────────────
    let module = match vba_emulator::parser::parse(src) {
        Ok(m) => m,
        Err(e) => {
            issues.push(vba_emulator::lint::Issue {
                code: "PARSE",
                severity: vba_emulator::lint::Severity::Error,
                line: 0,
                message: format!("{}", e),
            });
            // ⚠️ BOM е ПРИЧИНАТА за parse грешката (`[Lexer 1:1] unknown
            // character: '\u{feff}'`), затова върви ПЪРВА: иначе човекът вижда
            // „непознат символ“ и не знае, че проблемът е в записа на файла.
            issues.sort_by(|a, b| {
                (a.code != "BOM")
                    .cmp(&(b.code != "BOM"))
                    .then(a.line.cmp(&b.line))
                    .then(a.code.cmp(b.code))
            });
            return (issues, None);
        }
    };

    // ── 3. AST-based checks ───────────────────────────────────────────
    // Процедурите от ДРУГИТЕ модули — за L13 (R23). Махаме само тези на
    // ТОЗИ файл, защото те вече са в `module` (и при еднакво име локалното
    // трябва да печели). `idx` казва кой файл е текущият.
    let mut others: Vec<vba_emulator::ast::ProcedureDef> = Vec::new();
    let mut seen_here: Vec<String> = Vec::new();
    for p in &module.procedures {
        seen_here.push(format!("{}#{}#{:?}", p.name, p.params.len(), p.kind));
    }
    let _ = idx;
    let _ = files;
    for p in procs {
        let key = format!("{}#{}#{:?}", p.name, p.params.len(), p.kind);
        if let Some(pos) = seen_here.iter().position(|k| *k == key) {
            // Собствена процедура — махаме я веднъж от списъка.
            seen_here.remove(pos);
            continue;
        }
        others.push(p.clone());
    }
    issues.extend(vba_emulator::lint::lint_in_project(&module, src, &others));
    if let Some(w) = vba_emulator::lint::missing_option_explicit(&module, src) {
        issues.push(w);
    }
    // ── 4. Дублирани процедури в СЪЩИЯ модул ──────────────────────────
    //
    // Excel: `Ambiguous name detected` (compile error). Преди `lint` не
    // виждаше такова нещо, а интерпретаторът тихо ползваше **последната**
    // дефиниция — `r11` (`212`, макар файлът да е `474`) печаташе `second`.
    //
    // ⚠️ Само при **еднакъв вид**: `Property Get Total` + `Property Let Total`
    // е едно свойство с два достъпа, не дубликат (B13).
    let mut seen_in_file: Vec<(String, vba_emulator::ast::ProcedureKind)> = Vec::new();
    for p in &module.procedures {
        if p.name == vba_emulator::parser::MODULE_FIELD_MARKER {
            continue;
        }
        let lower = p.name.to_lowercase();
        if seen_in_file
            .iter()
            .any(|(n, k)| *n == lower && *k == p.kind)
        {
            issues.push(vba_emulator::lint::Issue {
                code: "L12",
                severity: vba_emulator::lint::Severity::Error,
                line: 0,
                message: format!(
                    "`{}` is declared more than once in this module - \
                     Excel says \"Ambiguous name detected\". Rename one of them.",
                    p.name
                ),
            });
        } else {
            seen_in_file.push((lower, p.kind));
        }
    }
    issues.sort_by(|a, b| a.line.cmp(&b.line).then(a.code.cmp(&b.code)));
    issues.dedup_by(|a, b| a.code == b.code && a.line == b.line && a.message == b.message);
    (issues, Some(module))
}
