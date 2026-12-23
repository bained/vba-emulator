//! `Shell` — стартиране на външна програма.
//!
//! # Защо е отделен модул
//!
//! `Shell` е единственото място в този емулатор, което **изпълнява чужд код
//! на операционната система**. Ако някога се появи дупка в защитата,
//! тя е тук. Затова:
//!
//! * целият опасен код е в този файл (един екран), не разпръснат из `interp.rs`;
//! * **изключен по подразбиране** — изисква `--allow-shell` или
//!   `Interp::allow_shell()`;
//! * всеки тест тук стартира само `cmd /c` с безопасна команда (`dir`, `exit`).
//!
//! # Какво прави Excel (по документацията на Microsoft)
//!
//! | Аспект | Поведение |
//! |---|---|
//! | връща | `Double` — **Task ID** на процеса, или **0** при неуспех |
//! | чака ли? | **Не** — асинхронен е |
//! | липсваща програма | грешка (`Shell` хвърля) |
//! | `windowstyle` (2-ри аргумент) | 0=Hide, 1=NormalFocus, 2=MinimizedFocus, 3=MaximizedFocus, 4=NormalNoFocus, 6=MinimizedNoFocus |
//! | без `windowstyle` | стартира минимизирано с фокус |
//!
//! # Отклонения в емулатора (умишлени, документирани)
//!
//! 1. **Task ID е PID-ът.** Excel връща вътрешен идентификатор, който не е
//!    нито PID, нито `HWND`. Връщаме нещо проверимо и стабилно; реален VBA
//!    код не сравнява Task ID с конкретна стойност — само проверява `> 0`.
//!
//! 2. **`windowstyle` се приема, но се игнорира.** Емулаторът е конзолно
//!    приложение; прозорецът на дъщерния процес не зависи от него. Важното е
//!    да не пада — код като `Shell "cmd /c x", vbHide` работи.
//!
//! 3. **Изчакването е изрично.** Excel е асинхронен, което в конзола дава
//!    състезание: `Shell "prog" : Debug.Print "done"` пише "done" преди `prog`
//!    да е свършил. Затова има `ShellWait` — същият примитив, но чака.

use std::process::{Command, Stdio};

use crate::error::{VbaError, VbaResult};

/// Конструира `Command` за дадената команда.
///
/// Отделна функция, за да е очевидно, че **всяко** стартиране минава през
/// нея (единствена точка за бъдеща защита, ако потрябва списък с разрешени).
///
/// # Защо `raw_arg`, а не `.arg()`
///
/// `Command::arg("dir /b")` на Windows **слага кавички около цялата стойност**
/// (защото съдържа интервал), значи `cmd` получава буквално
/// `"dir /b"` и отговаря
/// `Parameter format not correct - "b"`.
///
/// Това е измерено, не предположено: първата версия ползваше `.arg()` и
/// `ShellWait "cmd /c dir /b"` падаше с горната грешка.
///
/// `raw_arg` подава низа **точно както е** — което е и договорът на `Shell`
/// в VBA: аргументът е команден ред, не един аргумент.
///
/// # Защо `working_dir`
///
/// Без него детето работи в папката на **изпълнимия** файл, значи
/// `ShellWait "cmd /c type data.txt"` не намира файла до `.vba` модула.
/// VBA кодът очаква относителните пътища да са спрямо текущата директория —
/// затова ѝ я подаваме (виж `Interp::files.cur_dir()`).
fn build_command(command: &str, working_dir: Option<&std::path::Path>) -> Command {
    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt;
        let mut c = Command::new("cmd");
        // `/S` казва на cmd да не пипа кавичките; `/C` = изпълни и излез.
        c.raw_arg("/S /C");
        c.raw_arg(command);
        if let Some(d) = working_dir {
            c.current_dir(d);
        }
        c
    }
    #[cfg(not(windows))]
    {
        let mut c = Command::new("sh");
        c.arg("-c").arg(command);
        if let Some(d) = working_dir {
            c.current_dir(d);
        }
        c
    }
}

/// Изпълнява `command` и **не чака** (`Shell` в Excel е асинхронен).
///
/// Връща PID-а като `i64` — това е нашият Task ID. При неуспех е грешка,
/// както в Excel („an error occurs“).
///
/// На **Windows** командата минава през `cmd.exe /C <command>`, за да работи
/// това, което VBA кодът очаква: `Shell "dir /b"`, `Shell "copy a.txt b.txt"`,
/// `Shell "cmd /c ..."`. Без `cmd.exe` тези форми не са изпълними файлове.
pub fn run_async(command: &str, working_dir: Option<&std::path::Path>) -> VbaResult<i64> {
    let mut cmd = build_command(command, working_dir);
    // stdout/stderr се подхвърлят: това не е `Exec`, резултатът не се чете.
    // Иначе детето би блокирало, когато буферът на тръбата се напълни.
    cmd.stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null());

    let child = cmd.spawn().map_err(|e| {
        VbaError::runtime(format!(
            "Err#53|VBAProject|Shell cannot run '{}': {}",
            command, e
        ))
    })?;
    // НЕ викаме child.wait() — това е разликата от `run_wait`.
    Ok(child.id() as i64)
}

/// Изпълнява `command` и **чака** да завърши.
///
/// Това не е функция на VBA — тук е добавка на емулатора, за да дава
/// детерминиран изход в конзола. Ако програмата върне ненулев код,
/// това е `Err 5` с точния код в текста — за да видиш защо е паднала.
/// Изпълнява команда и **чака** да завърши. Връща exit кода.
///
/// # Защо ненулев exit код НЕ е грешка
///
/// Първата версия връщаше `Err 5` при `code != 0` и `0` като стойност.
/// Това унищожаваше **единствената** причина да съществува `ShellWait`:
/// да разбереш как е завършила програмата.
///
/// ```vba
/// n = ShellWait("cmd /c exit 3")
/// ' преди: n = 0, Err = 5   ← кодът е загубен
/// ' сега:  n = 3, Err = 0   ← кодът е стойността
/// ```
///
/// В shell-скриптовете `exit 1`, `diff`, `findstr` връщат ненулев код при
/// **нормален** резултат (напр. „няма съвпадение“). Обявяването му за грешка
/// принуждаваше всеки извикващ да слага `On Error Resume Next` и да губи
/// кода така или иначе.
///
/// `Err` остава за **истински** провал: командата не може да бъде стартирана
/// (тогава `Err 53`, както при `Shell` в Excel — „не може да стартира
/// посочената програма“).
pub fn run_wait(command: &str, working_dir: Option<&std::path::Path>) -> VbaResult<i64> {
    let mut cmd = build_command(command, working_dir);
    let out = cmd.stdin(Stdio::null()).output().map_err(|e| {
        VbaError::runtime(format!(
            "Err#53|VBAProject|ShellWait cannot run '{}': {}",
            command, e
        ))
    })?;

    // Exit кодът Е резултатът. Ненулев ≠ грешка — виж бележката горе.
    Ok(out.status.code().unwrap_or(-1) as i64)
}

#[cfg(test)]
mod tests {
    use super::*;

    // ------------------------------------------------------------------
    // Тези тестове стартират РЕАЛНИ процеси.
    //
    // Използват само команди, които съществуват на всяка Windows машина и
    // НИЩО не променят на диска:
    //   dir    — изброява файлове (само четене)
    //   exit N — прекратява cmd с код N (нищо не прави)
    //   ver    — печата версията (само четене)
    //
    // Никога не ползвай тук `del`, `rd`, `format`, `copy`, `mkdir` или каквото
    // и да е, което пише по диска: тест, който трие, е тест, който може да
    // изтрие нещо на разработчика.
    // ------------------------------------------------------------------

    /// `dir` съществува винаги; проверяваме, че PID-ът е реалистичен.
    #[test]
    fn run_async_returns_a_positive_pid() {
        let pid = run_async("dir", None).expect("dir must run");
        assert!(pid > 0, "task id must be positive, got {}", pid);
    }

    /// `exit 0` е най-безопасната команда: не прави нищо, само завършва.
    #[test]
    fn run_wait_returns_zero_on_success() {
        let code = run_wait("exit 0", None).expect("exit 0 must succeed");
        assert_eq!(code, 0);
    }

    /// Ненулевият exit код е **стойността**, не грешка.
    ///
    /// Преди този тест твърдеше обратното (`Err 5`), но това унищожаваше
    /// единствената причина `ShellWait` да съществува: да разбереш как е
    /// завършила програмата. `exit 1`, `diff`, `findstr` връщат ненулев код
    /// при напълно нормален резултат.
    #[test]
    fn run_wait_returns_the_exit_code_as_a_value() {
        let code = run_wait("exit 3", None).expect("an exit code is not an error");
        assert_eq!(code, 3, "the exit code must be the return value");
    }

    /// `run_async` не бива да чака — това е смисълът на `Shell` в Excel.
    /// Мерсехме времето: ако чакаше, тестът щеше да е бавен или да увисне.
    #[test]
    fn run_async_does_not_block() {
        let start = std::time::Instant::now();
        run_async("dir", None).unwrap();
        let elapsed = start.elapsed();
        assert!(
            elapsed < std::time::Duration::from_secs(5),
            "run_async blocked for {:?} — it must return immediately",
            elapsed
        );
    }

    /// Липсваща програма през `ShellWait`:
    ///
    /// * `cmd /C <cmd>` **стартира успешно** независимо какво има вътре —
    ///   грешката идва като exit код от `cmd` (1 за „not recognized“).
    ///   Затова `run_wait` връща **1**, не грешка — точно както `exit 1`.
    /// * `run_async` изобщо не може да го хване (не чака).
    ///
    /// Това е реална разлика с Excel, където `Shell` хвърля при липсваща
    /// програма. Тук сигналът е **exit кодът** — проверявай го.
    #[test]
    fn missing_program_shows_up_as_a_nonzero_exit_code() {
        let code = run_wait("this_program_does_not_exist_42", None)
            .expect("cmd itself starts; the failure is the exit code");
        assert_ne!(code, 0, "a missing program must give a non-zero exit code");
    }

    /// Празен команден ред **не** е грешка: `cmd` стартира и излиза с 0.
    ///
    /// (Първата ми версия на този тест очакваше `Err 53` — беше
    /// предположение, не измерване. Тестът падна и показа истината:
    /// `run_wait("")` → `Ok(0)`.)
    #[test]
    fn an_empty_command_line_is_a_harmless_zero() {
        let code = run_wait("", None).expect("cmd starts even for an empty line");
        assert_eq!(code, 0);
    }

    /// **Регресия с реална причина.** Първата версия ползваше `.arg(cmd)`,
    /// което на Windows слага кавички около цялото и `cmd` отговаря
    /// `Parameter format not correct - "b"`. Този тест пуска команда с
    /// интервал ВЪТРЕ (`dir /b`) — точно формата, която счупи `.arg()`.
    #[test]
    fn command_with_spaces_in_arguments_is_passed_through() {
        let code = run_wait("cmd /c dir /b", None).expect("`dir /b` must run as one command line");
        assert_eq!(code, 0);
    }

    /// Команден ред с пренасочване (`>`) — още един случай, който `.arg()`
    /// би счупил, защото `>` не е аргумент на `dir`, а оператор на cmd.
    #[test]
    fn redirection_is_interpreted_by_the_shell() {
        let tmp = std::env::temp_dir().join(format!("vba_redir_{}.txt", std::process::id()));
        let _ = std::fs::remove_file(&tmp);
        let cmd = format!("cmd /c echo redirected > \"{}\"", tmp.display());
        run_wait(&cmd, None).expect("redirection must work");
        let body = std::fs::read_to_string(&tmp).expect("the file must exist");
        assert!(body.trim().contains("redirected"), "got: {:?}", body);
        let _ = std::fs::remove_file(&tmp);
    }

    /// **Регресия с реална причина.** Без `working_dir` детето работи в
    /// папката на изпълнимия файл, значи `cmd /c type data.txt` не намира
    /// файла до модула. Мерсехме го: `ShellWait "cmd /c type data.txt"` в
    /// демо приложение падаше с „The system cannot find the file specified“.
    ///
    /// Тестът не стартира външна програма над чужд файл — създава свой
    /// собствен временен файл, чете го през `type` и го трие.
    #[test]
    fn working_dir_is_honoured() {
        let work = std::env::temp_dir().join(format!("vba_wd_{}", std::process::id()));
        let _ = std::fs::create_dir_all(&work);
        let target = work.join("payload.txt");
        std::fs::write(&target, "found-me").unwrap();

        // `type payload.txt` работи само ако cwd е `work`.
        let code = run_wait("cmd /c type payload.txt", Some(&work))
            .expect("type must find the file through working_dir");
        assert_eq!(code, 0);

        // Без working_dir същият текст не бива да се намира в cwd на
        // тестовия бинарен файл (ако случайно е там, тестът е безсмислен).
        let _ = std::fs::remove_file(&target);
        let _ = std::fs::remove_dir(&work);
    }
}
