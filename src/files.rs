//! **Файлов I/O** — изпълнение на `Open`/`Print #`/`Line Input #`/… за VBA.
//!
//! ## Защо това НЕ е COM
//!
//! `Open`, `Print #`, `Line Input #`, `Get #`, `Put #` са **ядро на VBA езика**
//! (`VBE7.DLL`), не Office библиотека. **Не изискват отметка** в
//! `Tools → References`. Затова ги емулираме директно.
//!
//! (За разлика от `CreateObject("Scripting.FileSystemObject")` — това Е COM
//! и се регистрира в `objects::COM_OBJECTS`.)
//!
//! ## Sandbox
//!
//! Всички файлове се отварят в **пясъчник** — директория, зададена при
//! създаването на `FileTable`. Така VBA код не може да изтрие нещо на
//! потребителя. Excel прави същото, когато макросите са блокирани.
//!
//! ## Семантика (проверена с реален Excel — виж `HANDOVER.md`)
//!
//! | Конструкт | Поведение |
//! |---|---|
//! | `Print #n, a; b` | `a` и `b` залепени **без** разделител |
//! | `Print #n, a, b` | `a` и `b` разделени с **табулация** до колона |
//! | `Print #n, a` | `a` + **CRLF** |
//! | `Print #n, a;` | `a` БЕЗ нов ред (следващият `Print` продължава) |
//! | `Print #n, a,` | `a` + табулация, без нов ред |
//! | `Write #n, a; b` | `"a","b"` + CRLF (кавички, запетаи) |
//! | `Write #n, True` | `#TRUE#` + CRLF |
//! | `Line Input #n, s` | цял ред без CRLF |
//! | `Open ... For Input` на липсващ | грешка 53 (`File not found`) |
//! | `Open ... As #f` вече отворен | грешка 55 (`File already open`) |
//! | `Close` без номер | затваря **всички** |

use std::collections::HashMap;
use std::fs;
use std::path::{Path, PathBuf};

use crate::ast::{OpenMode, PrintSep};
use crate::error::{VbaError, VbaResult};
use crate::value::VbaValue;

/// Един отворен файл.
struct FileHandle {
    /// Пълен път (в пясъчника).
    path: PathBuf,
    /// Режим, с който е отворен.
    mode: OpenMode,
    /// Съдържание в паметта (за Input/Binary/Append се чете, за Output е празно).
    data: Vec<u8>,
    /// Позиция (0-based байт).
    pos: usize,
    /// Има ли неписани промени (трябва `flush`).
    dirty: bool,
    /// Размерът на файла **преди** отварянето.
    ///
    /// Нужен заради `FileLen`: learn.microsoft.com казва, че за **отворен**
    /// файл `FileLen` връща размера „immediately before it was opened“. За
    /// `Output` файлът е изтрит на диска веднага, значи `fs::metadata` би
    /// дал 0 — затова пазим стойността тук.
    orig_len: usize,
}

impl FileHandle {
    fn new(path: PathBuf, mode: OpenMode, data: Vec<u8>, orig_len: usize) -> Self {
        // `Output` започва от 0; `Append` от края; `Input`/`Binary` от 0.
        let pos = if mode == OpenMode::Append {
            data.len()
        } else {
            0
        };
        FileHandle {
            path,
            mode,
            data,
            pos,
            dirty: false,
            orig_len,
        }
    }

    /// Записва буфера на диска (само ако има промени).
    fn flush(&mut self) -> VbaResult<()> {
        if !self.dirty {
            return Ok(());
        }
        fs::write(&self.path, &self.data).map_err(|e| {
            VbaError::runtime(format!("cannot write {}: {}", self.path.display(), e))
        })?;
        self.dirty = false;
        Ok(())
    }
}

/// Таблица на отворените файлове (по номер, както в VBA).
pub struct FileTable {
    /// Корен на пясъчника.
    sandbox: PathBuf,
    /// `true` = всичко е ограничено до `sandbox` (по подразбиране, безопасно).
    /// `false` = свободен достъп до файловата система (`--sandbox off`).
    ///
    /// **Защо е флаг, а не два различни типа:** `resolve()` е единственото
    /// място, което решава къде отива даден път. Ако имаше два типа, всяка
    /// операция (`open`, `kill`, `dir`, …) щеше да се дублира. С един флаг
    /// правилото за сигурност живее на едно място и не може да се размине.
    restricted: bool,
    /// Текуща директория за относителни пътища.
    ///
    /// В режим `restricted` това винаги е `sandbox`. В свободен режим
    /// `ChDir` я сменя (както в Excel) и `CurDir` я връща.
    cur_dir: PathBuf,
    /// Отворени файлове: `#n` → handle.
    files: HashMap<i64, FileHandle>,
    /// **Състояние на `Dir`** — остатъкът от списъка на текущото търсене.
    ///
    /// `Dir("*.txt")` започва **ново** търсене: имената се сортират и първото
    /// се връща, останалите се пазят тук. `Dir` **без аргумент** връща
    /// следващото (`remove(0)`) или `""` когато е изчерпано.
    ///
    /// Защо не `Option<DirIter>` с живо `fs::ReadDir`: файловете между две
    /// извиквания на `Dir` могат да се променят (VBA кодът може да трие), а
    /// Excel също снима списъка. Сортирането е нужно, защото
    /// `fs::read_dir` дава произволен ред, а Excel дава case-insensitive
    /// подреден ред.
    dir_state: Vec<String>,
}

impl FileTable {
    /// Създава таблица с даден пясъчник (**ограничен режим** — по подразбиране).
    pub fn new<P: Into<PathBuf>>(sandbox: P) -> Self {
        let sandbox = sandbox.into();
        let _ = fs::create_dir_all(&sandbox);
        FileTable {
            sandbox: sandbox.clone(),
            restricted: true,
            cur_dir: sandbox,
            files: HashMap::new(),
            dir_state: Vec::new(),
        }
    }

    /// **Свободен режим** (`--sandbox off`): достъп до цялата файлова система.
    ///
    /// `sandbox` се използва само като начална текуща директория (защото VBA
    /// код очаква `CurDir()` да върне нещо осмислено), но абсолютни пътища
    /// навсякъде са разрешени.
    ///
    /// ⚠️ **Това е изключване на защитата.** Кодът под тест може да трие,
    /// презаписва и чете всякакви файлове, до които процесът има права.
    /// Използвай само за код, на който вярваш.
    pub fn unrestricted<P: Into<PathBuf>>(dir: P) -> Self {
        let dir = dir.into();
        let _ = fs::create_dir_all(&dir);
        FileTable {
            sandbox: dir.clone(),
            restricted: false,
            cur_dir: dir,
            files: HashMap::new(),
            dir_state: Vec::new(),
        }
    }

    /// Дали е в ограничен режим (сандбокс).
    pub fn is_restricted(&self) -> bool {
        self.restricted
    }

    /// Коренът на пясъчника (в свободен режим — началната директория).
    pub fn sandbox(&self) -> &Path {
        &self.sandbox
    }

    /// `CurDir()` — текущата директория.
    ///
    /// В ограничен режим винаги е пясъчникът. В свободен режим е това,
    /// което `ChDir` е задал (или началната директория).
    pub fn cur_dir(&self) -> &Path {
        &self.cur_dir
    }

    /// `ChDir(path)` — сменя текущата директория.
    ///
    /// В ограничен режим е no-op (всичко е в пясъчника; да смениш
    /// директорията би позволило изход от него). В свободен режим работи
    /// като в Excel: несъществуваща директория → `Err 76`.
    pub fn ch_dir(&mut self, p: &str) -> VbaResult<()> {
        if self.restricted {
            return Ok(());
        }
        let target = if Path::new(p).is_absolute() {
            PathBuf::from(p)
        } else {
            self.cur_dir.join(p)
        };
        if !target.is_dir() {
            return Err(VbaError::runtime(format!(
                "Err#76|VBAProject|Path not found: {}",
                p
            )));
        }
        self.cur_dir = fs::canonicalize(&target).unwrap_or(target);
        Ok(())
    }

    /// Резолвва път спрямо текущата директория.
    ///
    /// **Ограничен режим (по подразбиране):** абсолютен път извън пясъчника
    /// → `Err 52`. Така дори грешен VBA код не може да изтрие
    /// `C:\Windows\...`. `canonicalize` се прилага преди проверката, за да
    /// не минава през `..` или symlink.
    ///
    /// **Свободен режим (`--sandbox off`):** пътят се връща както е зададен
    /// (абсолютен) или се слепва с текущата директория (относителен).
    fn resolve(&self, p: &str) -> VbaResult<PathBuf> {
        let path = Path::new(p);
        if !self.restricted {
            return Ok(if path.is_absolute() {
                path.to_path_buf()
            } else {
                self.cur_dir.join(path)
            });
        }
        let candidate = if path.is_absolute() {
            path.to_path_buf()
        } else {
            self.sandbox.join(path)
        };
        let canon_sandbox =
            fs::canonicalize(&self.sandbox).unwrap_or_else(|_| self.sandbox.clone());
        if path.is_absolute() {
            let canon_candidate = if candidate.exists() {
                fs::canonicalize(&candidate).unwrap_or_else(|_| candidate.clone())
            } else {
                match (candidate.parent(), candidate.file_name()) {
                    (Some(parent), Some(name)) => {
                        let par = fs::canonicalize(parent).unwrap_or_else(|_| parent.to_path_buf());
                        par.join(name)
                    }
                    _ => candidate.clone(),
                }
            };
            if !canon_candidate.starts_with(&canon_sandbox) {
                return Err(VbaError::runtime(format!(
                    "Err#52|VBAProject|path is outside the sandbox: {}",
                    p
                )));
            }
            Ok(canon_candidate)
        } else {
            Ok(candidate)
        }
    }

    /// `Open path For <mode> As #n`
    pub fn open(&mut self, path: &str, mode: OpenMode, file_num: i64) -> VbaResult<()> {
        if self.files.contains_key(&file_num) {
            return Err(VbaError::runtime(format!(
                "Err#55|VBAProject|File already open: #{}",
                file_num
            )));
        }
        let full = self.resolve(path)?;
        // Размерът ПРЕДИ отварянето — за `FileLen` на отворен файл
        // (learn.microsoft.com). ВАЖНО: хващаме го ПРЕДИ да трием файла
        // (`Output` го нулира веднага).
        let orig_len = fs::metadata(&full).map(|m| m.len() as usize).unwrap_or(0);
        let data = match mode {
            OpenMode::Input => {
                if !full.exists() {
                    return Err(VbaError::runtime(format!(
                        "Err#53|VBAProject|File not found: {}",
                        path
                    )));
                }
                fs::read(&full).map_err(|e| {
                    VbaError::runtime(format!("Err#76|VBAProject|Path not found: {}", e))
                })?
            }
            OpenMode::Output => Vec::new(),
            OpenMode::Append | OpenMode::Binary => {
                if full.exists() {
                    fs::read(&full).unwrap_or_default()
                } else {
                    Vec::new()
                }
            }
            OpenMode::Random => Vec::new(),
        };
        if let Some(parent) = full.parent() {
            fs::create_dir_all(parent)
                .map_err(|e| VbaError::runtime(format!("Err#76|VBAProject|{}", e)))?;
        }
        // ------------------------------------------------------------------
        // Кой режим какво прави с файла на диска?
        //
        // ИЗМЕРЕНО В РЕАЛЕН EXCEL (ProbeBinaryOpen.bas, 2026-12-21):
        //
        // | Режим   | Съществуващ файл        | Нов файл    |
        // |---------|-------------------------|-------------|
        // | Output  | **ТРИЕ** (LOF=0)        | създава     |
        // | Append  | запазва                 | създава     |
        // | Binary  | **ЗАПАЗВА** (LOF остава)| създава     |
        // | Input   | запазва                 | Err 53      |
        // | Random  | запазва                 | създава     |
        //
        // Доказателство за Binary: Put Double (8 байта) → Put Long (4 байта)
        // → LOF остава 8, а прочетеното като Double е `1.50000000000001`
        // (първите 4 байта са нови, вторите 4 — стари). Значи Write пише на
        // позиция 1 и НЕ съкращава.
        // ------------------------------------------------------------------
        match mode {
            // `Output` нулира дължината веднага (видимо за FileLen и Dir).
            OpenMode::Output => {
                let _ = fs::write(&full, b"");
            }
            // `Append`/`Binary`/`Random` създават файла само ако липсва —
            // съществуващото съдържание остава.
            OpenMode::Append | OpenMode::Binary | OpenMode::Random => {
                if !full.exists() {
                    let _ = fs::write(&full, b"");
                }
            }
            // `Input` не пипа диска (и вече сме проверили, че файлът съществува).
            OpenMode::Input => {}
        }
        let h = FileHandle::new(full, mode, data, orig_len);
        self.files.insert(file_num, h);
        Ok(())
    }

    /// `Close #n` — грешка 52, ако не е отворен.
    pub fn close(&mut self, file_num: i64) -> VbaResult<()> {
        let Some(mut h) = self.files.remove(&file_num) else {
            return Err(VbaError::runtime(format!(
                "Err#52|VBAProject|Bad file name or number: #{}",
                file_num
            )));
        };
        h.flush()
    }

    /// `Close` без номер — затваря всички (без грешка).
    pub fn close_all(&mut self) {
        let keys: Vec<i64> = self.files.keys().copied().collect();
        for k in keys {
            let _ = self.close(k);
        }
    }

    /// Връща handle или грешка 52.
    fn get_mut(&mut self, n: i64) -> VbaResult<&mut FileHandle> {
        self.files.get_mut(&n).ok_or_else(|| {
            VbaError::runtime(format!("Err#52|VBAProject|Bad file name or number: #{}", n))
        })
    }

    /// Записва байтове на текущата позиция (измества/разширява при нужда).
    fn write_at_pos(h: &mut FileHandle, bytes: &[u8]) {
        let start = h.pos;
        let end = start + bytes.len();
        if end > h.data.len() {
            h.data.resize(end, 0);
        }
        h.data[start..end].copy_from_slice(bytes);
        h.pos = end;
        h.dirty = true;
    }

    /// `Print #n, ...` — пише с VBA семантика.
    pub fn print(&mut self, n: i64, vals: &[VbaValue], trailing: PrintSep) -> VbaResult<()> {
        let text = format_print_parts(vals, trailing);
        let h = self.get_mut(n)?;
        Self::write_at_pos(h, text.as_bytes());
        Ok(())
    }

    /// `Write #n, ...` — CSV с кавички и CRLF.
    pub fn write(&mut self, n: i64, vals: &[VbaValue]) -> VbaResult<()> {
        let mut text = String::new();
        for (i, v) in vals.iter().enumerate() {
            if i > 0 {
                text.push(',');
            }
            text.push_str(&format_write_value(v));
        }
        text.push_str("\r\n");
        let h = self.get_mut(n)?;
        Self::write_at_pos(h, text.as_bytes());
        Ok(())
    }

    /// `Line Input #n` — цял ред без CRLF/LF.
    ///
    /// ## Измерено в Excel (ProbeEof.bas)
    ///
    /// `Print #f, ""` пише `\r\n` = **празен ред** с дължина 0.
    /// `Line Input` го прочита като `""` (празен низ).
    ///
    /// File: `a\r\n` + `\r\n` + `b\r\n` → три реда: `a`, ``, `b`.
    /// Това е разлика с `Print #f, "x";` + `Print #f, ""` (T3), което дава
    /// `x\r\n` — един ред `x`, защото `;` не слага нов ред.
    pub fn line_input(&mut self, n: i64) -> VbaResult<String> {
        let h = self.get_mut(n)?;
        let start = h.pos.min(h.data.len());
        let rest = &h.data[start..];
        // Намираме края на реда — първият `\n` ИЛИ остатъка.
        let mut end = rest.len();
        for (i, &b) in rest.iter().enumerate() {
            if b == b'\n' {
                end = i;
                break;
            }
        }
        // Редът е rest[..end] минус евентуален `\r` в края.
        let mut line = rest[..end].to_vec();
        if line.last() == Some(&b'\r') {
            line.pop();
        }
        // Нова позиция: след `\n` (или в края).
        let mut skip = end;
        if rest.get(skip) == Some(&b'\r') {
            skip += 1;
        }
        if rest.get(skip) == Some(&b'\n') {
            skip += 1;
        }
        h.pos = start + skip;
        Ok(String::from_utf8_lossy(&line).to_string())
    }

    /// `Input$(n, [#]f)` — чете точно `n` **знака** (байта) от текущата позиция.
    ///
    /// Това е каноничният начин за изчитане на цял файл в един низ:
    ///
    /// ```vb
    /// txt = Input$(LOF(f), f)
    /// ```
    ///
    /// Важно (както в Excel):
    /// * позицията е **след** прочетеното (следващото `Input$` продължава);
    /// * прочетеното е `String` (не масив);
    /// * ако файлът свърши по-рано → връща това, което има (без грешка);
    /// * `n <= 0` → `""` (Excel не хвърля грешка за `Input$(0, f)`).
    ///
    /// Байтовете се декодират като UTF-8 с `from_utf8_lossy` — както останалите
    /// низови операции в емулатора (`line_input` също ползва lossy декодиране).
    pub fn input_chars(&mut self, n: i64, fnum: i64) -> VbaResult<String> {
        let h = self.get_mut(fnum)?;
        if n <= 0 {
            return Ok(String::new());
        }
        let start = h.pos.min(h.data.len());
        let take = (n as usize).min(h.data.len() - start);
        let bytes = &h.data[start..start + take];
        let s = String::from_utf8_lossy(bytes).to_string();
        h.pos = start + take;
        Ok(s)
    }

    /// `EOF(n)`
    ///
    /// **Измерено в Excel (ProbeEof.bas, 2026-12-21):**
    ///
    /// | Сценарий | EOF |
    /// |---|---|
    /// | празен файл | `True` |
    /// | един ред `"only"`, след `Line Input` | `True` |
    /// | един ред `"only"`, след `Input #` | `True` |
    /// | **два реда**, след `Input #` на първия | **`False`** (има още) |
    /// | два реда, след втория | `True` |
    ///
    /// **ВАЖНО:** НЕ е „остават само разделители = EOF" — T5 го опровергава
    /// (`Input #f, a` оставя `\r\n"r2"\r\n` и Excel казва `False`).
    /// Затова `input_values` и `line_input` **напредват позицията след
    /// разделителите** — тогава `pos >= len` наистина значи край.
    pub fn eof(&self, n: i64) -> VbaResult<bool> {
        let h = self.files.get(&n).ok_or_else(|| {
            VbaError::runtime(format!("Err#52|VBAProject|Bad file name or number: #{}", n))
        })?;
        Ok(h.pos >= h.data.len())
    }

    /// `LOF(n)` — дължина в байтове.
    pub fn lof(&self, n: i64) -> VbaResult<i64> {
        let h = self.files.get(&n).ok_or_else(|| {
            VbaError::runtime(format!("Err#52|VBAProject|Bad file name or number: #{}", n))
        })?;
        Ok(h.data.len() as i64)
    }

    /// `Input #n, a, b, ...` — чете **поток от стойности**, не редове.
    ///
    /// ## Измерено в реален Excel 16.0 (ProbeInput.bas, 2026-12-21)
    ///
    /// | Вход | `Input #f, x, y, z` |
    /// |---|---|
    /// | `"a1","b1"` ⏎ `"a2","b2"` | `x=a1, y=b1, z=a2` — **прескача реда!** |
    /// | `42,3.5,hello` | `42` (Long), `3.5` (Double), `hello` (String) |
    /// | `a,,c` | `a`, `` (празно), `c` |
    /// | `  padded  , x ` | `padded`, `x` — **тримва** |
    /// | след края на файла | **Err 62** (`Input past end of file`) |
    ///
    /// **ВАЖНО:** `Input #` НЕ е пълен CSV парсер. Той НЕ разбира удвоени
    /// кавички: `"he said ""hi"""` дава `he said ` + `hi`. Затова
    /// `Write #` → `Input #` не е симетрично за низове с кавички (ограничение
    /// на самия VBA, не наша грешка).
    ///
    /// ## Защо „многоредов запис" работи
    ///
    /// CRLF е **просто разделител**, като запетаята. Затова `Input #f, a, b, c`
    /// на файл с два реда дава `a` от първия ред, `b` от първия, `c` от втория.
    pub fn input_values(&mut self, n: i64, count: usize) -> VbaResult<Vec<VbaValue>> {
        let h = self.get_mut(n)?;
        let mut out = Vec::with_capacity(count);
        for i in 0..count {
            match read_input_token(&mut h.data, &mut h.pos)? {
                Some(v) => out.push(v),
                None => {
                    // Измерено: четене след края → Err 62.
                    return Err(VbaError::runtime(
                        "Err#62|VBAProject|Input past end of file",
                    ));
                }
            }
            // След ПОСЛЕДНАТА стойност напредваме след разделителите, за да
            // е `EOF` коректен (измерено: T5 — два реда, след първия
            // `EOF=False`, защото позицията е на `"r2"`, не в края).
            if i + 1 == count {
                skip_separators(&h.data, &mut h.pos);
            }
        }
        Ok(out)
    }

    /// `Seek #n, pos` — 1-based позиция за **следващата** операция.
    ///
    /// learn.microsoft.com (`Seek` statement): *"Sets the position for the
    /// next read/write operation ... position: Number in the range
    /// 1 – 2,147,483,647."*
    ///
    /// Затова `Seek #n, 3` ⇒ вътрешният `pos` е 2 (0-based) и следващият
    /// `Get #n, , b` чете **третия** байт. Съответно `Loc(n)` е `pos + 1`
    /// и връща **3** веднага след `Seek #n, 3` — двете са в една и съща
    /// координатна система.
    pub fn seek(&mut self, n: i64, pos: i64) -> VbaResult<()> {
        let h = self.get_mut(n)?;
        h.pos = (pos.max(1) as usize) - 1;
        Ok(())
    }

    /// `Get #n, [pos], var` — чете `Len(var)` байта от бинарен файл.
    ///
    /// `ty` идва от `Dim` декларацията на `target` (виж `BinType`).
    /// Ако е `None` (недеклариран / Variant) → `Long` (4 байта).
    ///
    /// **Измерено:** `Get #` след края **не гърми** — чете каквото има
    /// (вероятно нули/боклук). Затова `EOF()` съществува.
    pub fn get(
        &mut self,
        n: i64,
        pos: Option<i64>,
        target: &str,
        ty: Option<BinType>,
    ) -> VbaResult<VbaValue> {
        let ty = ty.unwrap_or_else(BinType::default_for_undimmed);
        let want = ty.len();
        let h = self.get_mut(n)?;
        if let Some(p) = pos {
            h.pos = (p.max(1) as usize) - 1;
        }
        let start = h.pos;
        // Четем `want` байта; липсващите се запълват с 0 (както VBA).
        let mut buf = vec![0u8; want];
        let avail = h.data.len().saturating_sub(start);
        let take = want.min(avail);
        if take > 0 {
            buf[..take].copy_from_slice(&h.data[start..start + take]);
        }
        h.pos = start + want;
        let _ = target;
        Ok(bytes_to_value(&buf, ty))
    }

    /// `Put #n, [pos], value` — пише `Len(var)` байта в бинарен файл.
    ///
    /// `ty` идва от типа на `value` (или от `Dim` декларацията).
    pub fn put(
        &mut self,
        n: i64,
        pos: Option<i64>,
        value: &VbaValue,
        ty: Option<BinType>,
    ) -> VbaResult<()> {
        let ty = ty.unwrap_or_else(|| bin_type_of_value(value));
        let bytes = value_to_bytes(value, ty);
        let h = self.get_mut(n)?;
        if let Some(p) = pos {
            h.pos = (p.max(1) as usize) - 1;
        }
        Self::write_at_pos(h, &bytes);
        Ok(())
    }

    /// `SetAttr path, attributes` — задава атрибути на файл.
    ///
    /// ## Защо само `vbReadOnly`
    ///
    /// `SetAttr` приема сума от `vb*` флагове. Rust дава портативно само
    /// **readonly** (`fs::Permissions::set_readonly`); `vbHidden`,
    /// `vbSystem` и `vbArchive` изискват платформени извиквания
    /// (`SetFileAttributes` на Windows). Затова:
    ///
    /// * `vbReadOnly` (1) — прилага се/маха се **истински**;
    /// * всичко останало — **игнорира се** (както преди, но сега поне
    ///   read-only работи).
    ///
    /// **Измерено преди поправката:** `SetAttr ro, vbReadOnly` беше no-op →
    /// `GetAttr(ro)` връщаше `32`; Excel връща `33`.
    ///
    /// Липсващ файл → `Err 53`, както в Excel.
    pub fn set_attr(&self, path: &str, attrs: i64) -> VbaResult<()> {
        let full = self.resolve(path)?;
        let meta = fs::metadata(&full).map_err(|_| {
            VbaError::runtime(format!("Err#53|VBAProject|File not found: {}", path))
        })?;
        let mut perm = meta.permissions();
        perm.set_readonly(attrs & 1 != 0); // vbReadOnly
        fs::set_permissions(&full, perm)
            .map_err(|e| VbaError::runtime(format!("Err#75|VBAProject|{}", e)))
    }

    /// `Loc(n)` — текуща позиция, **семантика по режим на файла**.
    ///
    /// ## learn.microsoft.com (Loc function)
    ///
    /// > *Random* — number of the last record read or written.
    /// > *Sequential* — current byte position divided by 128.
    /// > *Binary* — position of the last byte read or written.
    ///
    /// ## Измерено в емулатора преди поправката
    ///
    /// `Open p For Input` → `Loc` връщаше **суровия байт** (8 за ред от 7
    /// байта). Excel връща **0** (`8 \ 128`).
    ///
    /// **Защо Binary е `pos + 1` (а не „последният байт“):**
    /// документацията на `Loc` казва „position of the last byte read or
    /// written“, но това е двусмислено. Решаващо е изречението от
    /// `Seek` **statement** (същата координатна система, същите номера):
    ///
    /// > *"Sets the position for the **next** read/write operation ...
    /// > position: Number in the range 1 – 2,147,483,647."*
    ///
    /// `Seek #n, 3` оставя следващата операция на байт 3, значи `Loc`
    /// трябва да даде 3 — вътрешният `pos` е 1 (0-based), т.е.
    /// `Loc = pos + 1`. Измерено в емулатора: след `Seek #3, 3` →
    /// `Loc = 2` (беше с грешния `max(1)`), а `Get` на един байт от
    /// началото дава `Loc = 2`.
    pub fn loc(&self, n: i64) -> VbaResult<i64> {
        let h = self.files.get(&n).ok_or_else(|| {
            VbaError::runtime(format!("Err#52|VBAProject|Bad file name or number: #{}", n))
        })?;
        Ok(match h.mode {
            // Sequential: байтовата позиция, делена на 128 (пълни 128-байтови
            // блокове). Информацията не се ползва по предназначение — така е
            // и в Excel.
            OpenMode::Input | OpenMode::Output | OpenMode::Append => (h.pos as i64) / 128,
            // Binary: 1-based позиция на СЛЕДВАЩИЯ байт (`pos` е 0-based);
            // в същата координатна система като `Seek #n, pos`.
            OpenMode::Binary => h.pos as i64 + 1,
            // Random: брой записи — нашият Random още не пази record size,
            // затова 1-based байтова позиция (същата формула като Binary).
            OpenMode::Random => h.pos as i64 + 1,
        })
    }

    /// `FreeFile` — първият свободен номер.
    pub fn free_file(&self) -> i64 {
        for n in 1..=511 {
            if !self.files.contains_key(&n) {
                return n;
            }
        }
        512
    }

    /// `Dir[(pathname[, attributes])]` — итерира файлове по шаблон.
    ///
    /// ## Семантика (learn.microsoft.com, Dir function)
    ///
    /// * `Some(pat)` — **ново** търсене: `pat` може да съдържа директория и
    ///   шаблон (`C:\dir\*.txt`). Връща **първото** име и помни останалите.
    /// * `None` — `Dir` **без аргумент**: връща **следващото** име от
    ///   текущото търсене.
    /// * `""` = няма (повече) съвпадения — **не е грешка**.
    ///
    /// Измерено в Excel: `Dir` връща **само името**, не пътя. Затова
    /// `Dir("C:\dir\*.txt")` → `a.txt` (не `C:\dir\a.txt`).
    ///
    /// **Сортиране:** Excel дава имената в case-insensitive подреден ред;
    /// `fs::read_dir` — в произволен. Затова сортираме.
    ///
    /// **Празен резултат → `dir_state` е празен.** Затова `None` трябва да
    /// провери `is_empty()` **преди** `remove(0)` — иначе паника
    /// `removal index (is 0) should be < len`.
    ///
    /// **Ограничение:** аргументът `attributes` (втори) **не се поддържа**.
    /// `Dir("*", vbDirectory)` в емулатора връща същото като `Dir("*")`, т.е.
    /// **само файлове**, без директории. Документирано в `dir.md`.
    pub fn dir(&mut self, pattern: Option<&str>) -> VbaResult<String> {
        let Some(pat) = pattern else {
            // `Dir` без аргумент → следващото от текущото търсене.
            // ВАЖНО: проверката за празен вектор е ЗАДЪЛЖИТЕЛНА преди
            // `remove(0)` — иначе паника при изчерпан списък.
            if self.dir_state.is_empty() {
                return Ok(String::new());
            }
            return Ok(self.dir_state.remove(0));
        };

        // Между две `Dir(...)` извиквания (напр. `MkDir`, `Kill`, `FileCopy`,
        // `Open For Output`) файловете на диска се променят. Изхвърляме
        // стария списък, дори четенето да се провали — иначе `Dir` без
        // аргумент щеше върне име от отдавна приключило търсене.
        self.dir_state.clear();

        let (dir, name_pat) = split_pattern(pat);
        // Абсолютен път извън пясъчника → Err 52 (същата защита като `Open`).
        let full_dir = self.resolve(&dir)?;

        let mut names: Vec<String> = Vec::new();
        if let Ok(entries) = fs::read_dir(&full_dir) {
            for entry in entries.flatten() {
                let Ok(ft) = entry.file_type() else { continue };
                // Без `attributes` (виж ограничението по-горе) — само файлове.
                if !ft.is_file() {
                    continue;
                }
                let name = entry.file_name().to_string_lossy().to_string();
                if glob_match(&name_pat, &name) {
                    names.push(name);
                }
            }
        }

        // Case-insensitive ред, както в Excel (на Windows).
        names.sort_by(|a, b| a.to_lowercase().cmp(&b.to_lowercase()).then(a.cmp(b)));
        self.dir_state = names;

        if self.dir_state.is_empty() {
            return Ok(String::new());
        }
        Ok(self.dir_state.remove(0))
    }

    /// `FileLen(path)` — дължина в байтове.
    ///
    /// ## learn.microsoft.com (FileLen function)
    ///
    /// > *"If the specified file is **open** when the FileLen function is
    /// > called, the value returned represents the size of the file
    /// > **immediately before it was opened**."*
    ///
    /// Точно това измервахме като „мистерията на FileLen“ в
    /// `HANDOVER.md` §3 — вика̀н докато файлът е отворен за `Output`, връща
    /// старото съдържание, а не новото.
    ///
    /// ## Грешки
    ///
    /// `FileLen("C:\no_such_path\no.txt")` → **Err 76** (`Path not found`),
    /// измерено с ProbeFileLenMissing.bas. Преди връщахме `0` **тихо** —
    /// това е _тих бъг_: код с `On Error` не можеше да разбере, че файлът
    /// липсва.
    ///
    /// **Защо проверяваме отворените файлове първи:** `Open For Output`
    /// трие файла на диска веднага, значи `fs::metadata` би дал `0`. Excel
    /// връща размера **преди** отварянето. Затова помним
    /// `orig_len` в `FileHandle` (виж `FileHandle::new`).
    pub fn file_len(&self, path: &str) -> VbaResult<i64> {
        let full = self.resolve(path)?;
        // Ако файлът е отворен — размерът ПРЕДИ отварянето (измерено в Excel).
        for h in self.files.values() {
            if h.path == full {
                return Ok(h.orig_len as i64);
            }
        }
        match fs::metadata(&full) {
            Ok(m) => Ok(m.len() as i64),
            Err(_) => Err(VbaError::runtime(format!(
                "Err#76|VBAProject|Path not found: {}",
                path
            ))),
        }
    }

    /// `Kill path`
    ///
    /// ## Измерено в реален Excel (ProbeKill.bas, 2026-12-21)
    ///
    /// | Сценарий | Excel |
    /// |---|---|
    /// | `Kill` съществуващ, затворен файл | `err=0` ✅ |
    /// | `Kill` несъществуващ | **Err 53** (`File not found`) |
    /// | **`Kill` на ОТВОРЕН файл** (`Open ... As #f` без `Close`) | **Err 55** (`File already open`) |
    /// | `Kill` след `Close` | `err=0` ✅ |
    ///
    /// **ВАЖНО:** без проверката за отворен файл Windows дава сурова I/O
    /// грешка вместо VBA `Err 55`. Затова проверяваме `self.files` първо.
    pub fn kill(&self, path: &str) -> VbaResult<()> {
        let full = self.resolve(path)?;
        // 1. Файлът трябва да съществува → иначе Err 53.
        if !full.exists() {
            return Err(VbaError::runtime(format!(
                "Err#53|VBAProject|File not found: {}",
                path
            )));
        }
        // 2. Не може да се трие ОТВОРЕН файл → Err 55 (измерено в Excel).
        for (num, h) in &self.files {
            if h.path == full {
                return Err(VbaError::runtime(format!(
                    "Err#55|VBAProject|File already open: #{}",
                    num
                )));
            }
        }
        // 3. Трием.
        fs::remove_file(&full).map_err(|e| VbaError::runtime(format!("Err#75|VBAProject|{}", e)))
    }

    /// `FileCopy src, dst`
    pub fn file_copy(&self, src: &str, dst: &str) -> VbaResult<()> {
        let s = self.resolve(src)?;
        let d = self.resolve(dst)?;
        fs::copy(&s, &d).map_err(|e| VbaError::runtime(format!("Err#53|VBAProject|{}", e)))?;
        Ok(())
    }

    /// `MkDir path`
    pub fn mk_dir(&self, path: &str) -> VbaResult<()> {
        let full = self.resolve(path)?;
        fs::create_dir_all(&full).map_err(|e| VbaError::runtime(format!("Err#76|VBAProject|{}", e)))
    }

    /// `RmDir path`
    pub fn rm_dir(&self, path: &str) -> VbaResult<()> {
        let full = self.resolve(path)?;
        fs::remove_dir(&full).map_err(|e| VbaError::runtime(format!("Err#75|VBAProject|{}", e)))
    }

    // ------------------------------------------------------------------
    // Околна среда (Environ) и атрибути
    // ------------------------------------------------------------------

    /// `Environ("TEMP")` — променлива на средата.
    ///
    /// **В ограничен режим (по подразбиране) `TEMP`/`TMP` се пренасочват към
    /// пясъчника.** Иначе реален код, който прави
    /// `Open Environ("TEMP") & "\x.txt"`, щеше да получи път извън пясъчника и
    /// `resolve()` щеше да го отхвърли с `Err 52`. Така кодът работи **и** е
    /// защитен. Това е умишлено отклонение от Excel.
    ///
    /// **В свободен режим (`--sandbox off`) няма защо да лъжем:** връщаме
    /// истинската стойност, точно както Excel. Иначе приложение, което пише
    /// в `Environ("TEMP")`, щеше тихо да пише на друго място.
    pub fn environ(&self, name: &str) -> String {
        let upper = name.to_uppercase();
        if self.restricted && (upper == "TEMP" || upper == "TMP") {
            return self.sandbox.to_string_lossy().to_string();
        }
        std::env::var(&upper).unwrap_or_default()
    }

    /// `Environ(n)` — **целият ред** `"NAME=value"` на позиция `n` (1-based).
    ///
    /// learn.microsoft.com: *"If you specify number, the string occupying that
    /// numeric position in the environment-string table is returned. In this
    /// case, Environ returns all of the text, including envstring."*
    /// *"If there is no environment string in the specified position, Environ
    /// returns a zero-length string."*
    ///
    /// Позициите са произволни (не са азбучни) — Excel ги взема от таблицата
    /// на процеса. Затова и тук: `std::env::vars()` в реда, който ОС дава.
    ///
    /// **Пясъчник:** в ограничен режим `TEMP`/`TMP` се **заместват** с
    /// пясъчника, за да съвпадат с `Environ("TEMP")` — иначе едно и също име
    /// би дало различна стойност през двете форми.
    ///
    /// **Защо 1-based:** Microsoft брои от 1. `Environ(0)` и отрицателните
    /// дават `""` (както Excel, където няма позиция 0).
    pub fn environ_at(&self, n: i64) -> String {
        if n < 1 {
            return String::new();
        }
        let idx = (n - 1) as usize;
        // Пропускаме „псевдо“-променливите на cmd.exe (`=C:=C:\path`,
        // `=::=::\`). Те имат ПРАЗНО име и Excel ги НЕ показва в таблицата
        // си — Environ(1) в VBA не дава `=::=::\`. Иначе цикълът от примера
        // на Microsoft спира на първия ред.
        let mut vars: Vec<(String, String)> = std::env::vars()
            .filter(|(name, _)| !name.is_empty() && !name.starts_with('='))
            .collect();
        // Стабилен ред между извикванията (иначе `Environ(1)` може да е
        // различна променлива на всеки ред — объркващо за пример като
        // Microsoft-овия цикъл).
        vars.sort_by(|a, b| a.0.cmp(&b.0));
        let Some((name, value)) = vars.get(idx) else {
            return String::new();
        };
        if self.restricted
            && (name.eq_ignore_ascii_case("TEMP") || name.eq_ignore_ascii_case("TMP"))
        {
            return format!("{}={}", name, self.sandbox.to_string_lossy());
        }
        format!("{}={}", name, value)
    }

    /// `FileDateTime(path)` — OLE Automation serial (дни от 1899-12-30).
    pub fn file_datetime(&self, path: &str) -> VbaResult<f64> {
        let full = self.resolve(path)?;
        let meta = fs::metadata(&full).map_err(|_| {
            VbaError::runtime(format!("Err#53|VBAProject|File not found: {}", path))
        })?;
        let modified = meta
            .modified()
            .map_err(|e| VbaError::runtime(format!("Err#75|VBAProject|{}", e)))?;
        let dur = modified
            .duration_since(std::time::UNIX_EPOCH)
            .unwrap_or_default();
        // Unix epoch (1970-01-01) в OLE serial е 25569 дни.
        let unix_days = dur.as_secs_f64() / 86400.0;
        Ok(25569.0 + unix_days)
    }

    /// `GetAttr(path)` — атрибути на файл (сума от `vb*` константите).
    ///
    /// ## Измерено в Excel + learn.microsoft.com (GetAttr function)
    ///
    /// | Обект | `GetAttr` |
    /// |---|---|
    /// | нормален файл | **32** (`vbArchive`) — Windows слага Archive на нов файл |
    /// | директория | **16** (`vbDirectory`), без Archive |
    /// | четим само (`attrib +R`) | `32 Or 1` = **33** |
    /// | липсващ | **Err 53** (`File not found`) |
    ///
    /// **Защо Archive се слага винаги за файл:** Microsoft дефинира
    /// `vbArchive = 32` като „File has changed since last backup“. Windows
    /// маркира всеки нов/променен файл с Archive, затова на практика всеки
    /// файл го има. Документацията дава същия пример: `GetAttr("MYDIR")`
    /// връща `16`.
    ///
    /// **Защо директорията НЕ получава Archive:** измерено — `GetAttr` на
    /// папка дава точно `16`, не `48`. Затова разклонението е или/или.
    ///
    /// **`vbHidden` / `vbSystem` не се връщат:** `fs::metadata` не дава
    /// тези битове портативно. В пясъчника (`%TEMP%\vba_sandbox`) файловете
    /// не са скрити, така че разликата е нулева там. Документирано.
    pub fn get_attr(&self, path: &str) -> VbaResult<i64> {
        let full = self.resolve(path)?;
        let meta = fs::metadata(&full).map_err(|_| {
            VbaError::runtime(format!("Err#53|VBAProject|File not found: {}", path))
        })?;
        if meta.is_dir() {
            return Ok(16); // vbDirectory
        }
        // Файл: Archive винаги (Windows), плюс ReadOnly ако е зададен.
        let mut bits = 32i64; // vbArchive
        if meta.permissions().readonly() {
            bits |= 1; // vbReadOnly
        }
        Ok(bits)
    }
}

// ---------------------------------------------------------------------------
// Директория / шаблон — за `Dir`
// ---------------------------------------------------------------------------

/// Разделя `pathname` на (директория, шаблон за името).
///
/// * `"C:\dir\*.txt"` → (`"C:\dir"`, `"*.txt"`)
/// * `"*.txt"`        → (`"."`, `"*.txt"`) — относително към текущата
/// * `"C:\dir\"`      → (`"C:\dir"`, `""`) — Excel изисква шаблон
///
/// **Защо `rfind` на `'\\'` и на `'/'`:** VBA кодът на Windows пише `\`, но
/// път от конфигурация или от `Environ("TEMP")` може да е с `/`. Двете форми
/// се срещат в реални макроси, затова приемаме по-дясното от двете.
///
/// **Защо `("." , pat)` при липса на разделител:** `"."` се резолвва към
/// текущата директория на таблицата (`cur_dir` / пясъчника) — точно както
/// Excel търси в текущата папка.
fn split_pattern(pat: &str) -> (String, String) {
    let bs = pat.rfind('\\');
    let fw = pat.rfind('/');
    let cut = match (bs, fw) {
        (Some(a), Some(b)) => Some(a.max(b)),
        (Some(a), None) => Some(a),
        (None, Some(b)) => Some(b),
        (None, None) => None,
    };
    match cut {
        Some(i) => {
            let dir = &pat[..i];
            let name = &pat[i + 1..];
            let dir = if dir.is_empty() {
                // `"*.txt"` след разбор не стига тук, но `"\*.txt"` стига —
                // водещ разделител значи корен на текущото устройство.
                String::from("\\")
            } else {
                dir.to_string()
            };
            (dir, name.to_string())
        }
        None => (String::from("."), pat.to_string()),
    }
}

/// Съвпадение на име с шаблон от `Dir` — `*` (всичко) и `?` (един символ).
///
/// **Case-insensitive**, както е `Dir` в Excel на Windows: `Dir("*.TXT")`
/// намира `a.txt`.
///
/// **Backtracking:** жадният `*` без връщане назад се проваля на
/// `"*1.txt"` срещу `"a1.txt1.txt"`. Затова пазим позицията на последния `*`
/// и при неуспех връщаме шаблона след него с една стъпка напред в името.
/// Класическият алгоритъм (O(n·m) в най-лошия случай, но без рекурсия —
/// значи без препълване на стека при дълги имена).
///
/// **`.` в шаблона е обикновен символ**, не „произволен“ — това е глоб, не
/// регулярен израз. Важно е, защото `Dir("a.txt")` не бива да намери `aXtxt`.
fn glob_match(pattern: &str, name: &str) -> bool {
    // Работим с байтове: `?` трябва да е 1 СИМВОЛ, не 1 байт. Затова
    // свеждаме до `Vec<char>` — имената в пясъчника обикновено са ASCII,
    // но Unicode имена (кирилица) се срещат.
    let p: Vec<char> = pattern.chars().flat_map(|c| c.to_lowercase()).collect();
    let s: Vec<char> = name.chars().flat_map(|c| c.to_lowercase()).collect();

    let mut pi = 0usize; // позиция в шаблона
    let mut si = 0usize; // позиция в името
    let mut star: Option<usize> = None; // индекс на последния `*` в шаблона
    let mut resume = 0usize; // позиция в името, от която да продължим след `*`

    while si < s.len() {
        if pi < p.len() && (p[pi] == '?' || p[pi] == s[si]) {
            pi += 1;
            si += 1;
        } else if pi < p.len() && p[pi] == '*' {
            star = Some(pi);
            resume = si;
            pi += 1;
        } else if let Some(st) = star {
            // Неуспех — връщаме се след `*` и мърдаме името с една стъпка.
            pi = st + 1;
            resume += 1;
            si = resume;
        } else {
            return false;
        }
    }
    // Остатъкът от шаблона трябва да е само `*`.
    while pi < p.len() && p[pi] == '*' {
        pi += 1;
    }
    pi == p.len()
}

// ---------------------------------------------------------------------------
// Binary формат (Get # / Put #) — измерен в реален Excel (ProbeBinary.bas)
// ---------------------------------------------------------------------------

/// Колко байта заема VBA тип в binary файл.
///
/// ## Измерено в реален Excel 16.0 (ProbeBinary.bas, 2026-12-21)
///
/// `Len(v)` на променлива от типа:
///
/// | Тип | Байтове |
/// |---|---|
/// | `Integer` | **2** |
/// | `Long` | **4** |
/// | `Double` | **8** |
/// | **`Boolean`** | **2** (не 1!) |
/// | `String` (динамичен) | `Len(s)` — но `Get #` НЕ работи (виж долу) |
/// | `String * N` | N |
/// | `Date` | 8 |
/// | `Variant` | 16 + съдържание (не поддържаме за binary) |
///
/// **⚠️ Ограничение на VBA:** `Get #f, , s` с **динамичен** `String` не
/// чете (връща `""`). Измерено T7: `Put #f, , "ABCDE"` след `Get #f, , s`
/// дава `s=""`, `len=0`. Затова за binary низове се ползва `String * N`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BinType {
    /// 1 байт, unsigned. **Измерено в Excel:** `Dim b As Byte` →
    /// `Len(b)` = 1. Преди `Byte` се мапваше към `Integer` (2 байта) —
    /// грешно: `Get #f, , b` прескачаше 2 байта и `Loc` се местеше с 2.
    Byte,
    /// 2 байта, little-endian signed.
    Integer,
    /// 4 байта, little-endian signed.
    Long,
    /// 8 байта, IEEE 754.
    Double,
    /// 4 байта, IEEE 754.
    Single,
    /// 2 байта, little-endian (-1 = True, 0 = False).
    Boolean,
    /// 8 байта, OLE Automation serial.
    Date,
    /// `String * N` — фиксирана дължина.
    FixedString(usize),
}

impl BinType {
    /// Колко байта заема типът.
    pub fn len(self) -> usize {
        match self {
            BinType::Byte => 1,
            BinType::Integer => 2,
            BinType::Long => 4,
            BinType::Double => 8,
            BinType::Single => 4,
            BinType::Boolean => 2,
            BinType::Date => 8,
            BinType::FixedString(n) => n,
        }
    }

    /// От VBA име на тип (`Dim x As Long` → `"Long"`).
    ///
    /// `None` за `Variant`/`String` без фиксирана дължина — `Get #` не работи
    /// с тях (измерено).
    pub fn from_vba_type(name: &str) -> Option<Self> {
        let lower = name.to_lowercase();
        // `String * 20`
        if let Some(rest) = lower.strip_prefix("string *") {
            return rest.trim().parse::<usize>().ok().map(BinType::FixedString);
        }
        match lower.as_str() {
            "integer" | "int" => Some(BinType::Integer),
            "long" => Some(BinType::Long),
            "double" => Some(BinType::Double),
            "single" => Some(BinType::Single),
            "boolean" => Some(BinType::Boolean),
            "date" => Some(BinType::Date),
            "byte" => Some(BinType::Byte),
            _ => None,
        }
    }

    /// Тип по подразбиране за `Variant` → `Long` (най-често срещаното в
    /// binary I/O). Ако променливата няма декларация, ползваме това.
    pub fn default_for_undimmed() -> Self {
        BinType::Long
    }
}

/// `Print #` представяне на една стойност.
///
/// **Разлики от `Write #`:** без кавички около низовете, `True`/`False`
/// (не `#TRUE#`/`#FALSE#`), датата е във формат на локала (не `#...#`).
pub fn format_print_value(v: &VbaValue) -> String {
    match v {
        VbaValue::Empty | VbaValue::Null => String::new(),
        VbaValue::Bool(b) => {
            if *b {
                "True".to_string()
            } else {
                "False".to_string()
            }
        }
        VbaValue::Int(i) => i.to_string(),
        VbaValue::Float(f) => crate::value::VbaValue::Float(*f).as_string(),
        VbaValue::Date(d) => crate::date::display_from_serial(*d),
        VbaValue::Str(s) => s.clone(),
        other => format!("{}", other),
    }
}

/// Сглобява `Print #` ред.
///
/// `trailing` е разделителят след **последния** аргумент:
/// - `Newline` → CRLF
/// - `Semicolon` → нищо (следващият `Print #` продължава на същия ред)
/// - `Comma` → табулация
pub fn format_print_parts(vals: &[VbaValue], trailing: PrintSep) -> String {
    let mut s = String::new();
    for v in vals {
        s.push_str(&format_print_value(v));
    }
    match trailing {
        PrintSep::Newline => s.push_str("\r\n"),
        PrintSep::Semicolon => {}
    }
    s
}

/// `Write #` представяне (кавички около низове, `#TRUE#`, `#дата#`).
pub fn format_write_value(v: &VbaValue) -> String {
    match v {
        VbaValue::Empty => String::new(),
        VbaValue::Null => "#NULL#".to_string(),
        VbaValue::Bool(b) => {
            if *b {
                "#TRUE#".to_string()
            } else {
                "#FALSE#".to_string()
            }
        }
        VbaValue::Int(i) => i.to_string(),
        VbaValue::Float(f) => crate::value::VbaValue::Float(*f).as_string(),
        VbaValue::Date(d) => format!("#{}#", crate::date::display_from_serial(*d)),
        VbaValue::Str(s) => {
            let mut out = String::with_capacity(s.len() + 2);
            out.push('"');
            for ch in s.chars() {
                if ch == '"' {
                    out.push('"');
                    out.push('"');
                } else {
                    out.push(ch);
                }
            }
            out.push('"');
            out
        }
        other => format!("\"{}\"", other),
    }
}

// ---------------------------------------------------------------------------
// `Input #` — токенизатор на поток от стойности
// ---------------------------------------------------------------------------

/// Прескача разделители (CR, LF, интервали, tab, запетаи) от `pos`.
///
/// Използва се **след** прочитане на последната стойност от `Input #`, за да
/// е `EOF` коректен: позицията трябва да е на следващата СТОЙНОСТ (или в
/// края), не на `\r\n` между редовете.
fn skip_separators(data: &[u8], pos: &mut usize) {
    while *pos < data.len() && matches!(data[*pos], b'\r' | b'\n' | b' ' | b'\t' | b',') {
        *pos += 1;
    }
}

/// Чете **една** стойност от файловия поток, като прескача разделители.
///
/// Разделители (според реалния Excel, ProbeInput.bas):
/// * `,` — между стойностите в един ред
/// * CRLF / LF — между редовете (**еднакъв разделител**, не „край на запис“)
/// * интервали и табулации около стойността — тримват се
///
/// Типизация (измерено):
/// * `42` → `Long`
/// * `3.14` → `Double`
/// * `#TRUE#` / `#FALSE#` → `Bool`
/// * `"низ"` → `String` (кавичките се махат)
/// * празно поле между две запетаи → **празен низ**
///
/// **ВАЖНО:** удвоени кавички (`""`) НЕ се разбират като escaped кавичка —
/// точно както в Excel. `"he said ""hi"""` дава `he said ` и после отделен
/// токен `hi`. Това е ограничение на самия VBA.
///
/// Връща `None`, ако потокът е изчерпан (→ Err 62 от викащия).
fn read_input_token(data: &[u8], pos: &mut usize) -> VbaResult<Option<VbaValue>> {
    // 1. Прескачаме разделители (интервали, tab, запетаи, CR, LF).
    //    ВАЖНО: запетаята е разделител, значи `a,,c` дава празно поле.
    //    За да различим „празно поле“ от „няма повече данни“, помним дали
    //    сме видели запетая.
    let mut saw_separator = false;
    while *pos < data.len() {
        match data[*pos] {
            b' ' | b'\t' | b'\r' | b'\n' => {
                *pos += 1;
            }
            b',' => {
                saw_separator = true;
                *pos += 1;
                // След запетая следващата стойност може да е празна —
                // прескачаме само интервали/tab (не още една запетая).
                while *pos < data.len() && matches!(data[*pos], b' ' | b'\t') {
                    *pos += 1;
                }
                break;
            }
            _ => break,
        }
    }
    if *pos >= data.len() {
        // Изчерпан поток. Ако последният символ беше `,` — има още едно
        // (празно) поле, както в Excel: `"a,"` → `a`, ``.
        return if saw_separator {
            Ok(Some(VbaValue::Str(String::new())))
        } else {
            Ok(None)
        };
    }

    // 2. Стойност в кавички.
    if data[*pos] == b'"' {
        *pos += 1;
        let start = *pos;
        while *pos < data.len() && data[*pos] != b'"' {
            *pos += 1;
        }
        let s = String::from_utf8_lossy(&data[start..*pos]).to_string();
        if *pos < data.len() {
            *pos += 1; // затваряща кавичка
        }
        // ВАЖНО (измерено, T10): НЕ прескачаме до разделител.
        // Excel чете последователни кавичкови низове като ОТДЕЛНИ стойности:
        //   "he said ""hi"""  →  "he said "  и  "hi"
        // Ако прескачахме, `hi` щеше да изчезне. Затова оставяме позицията
        // точно след затварящата кавичка.
        return Ok(Some(VbaValue::Str(s)));
    }

    // 3. Некавичена стойност — до разделител.
    let start = *pos;
    while *pos < data.len() && !matches!(data[*pos], b',' | b'\r' | b'\n') {
        *pos += 1;
    }
    let raw = String::from_utf8_lossy(&data[start..*pos]).to_string();
    let trimmed = raw.trim();
    Ok(Some(parse_scalar(trimmed)))
}

/// `42` → Int, `3.14` → Float, `#TRUE#` → Bool, иначе String.
fn parse_scalar(tok: &str) -> VbaValue {
    let t = tok.trim();
    if t.is_empty() {
        return VbaValue::Str(String::new());
    }
    if t.eq_ignore_ascii_case("#TRUE#") {
        return VbaValue::Bool(true);
    }
    if t.eq_ignore_ascii_case("#FALSE#") {
        return VbaValue::Bool(false);
    }
    if t.eq_ignore_ascii_case("#NULL#") {
        return VbaValue::Null;
    }
    if let Ok(i) = t.parse::<i64>() {
        return VbaValue::Int(i);
    }
    if let Ok(f) = t.parse::<f64>() {
        return VbaValue::Float(f);
    }
    VbaValue::Str(t.to_string())
}

/// Стойност → `Long` (за файлов номер).
#[allow(dead_code)]
fn value_to_long(v: &VbaValue) -> VbaResult<i64> {
    v.as_int()
        .ok_or_else(|| VbaError::runtime(format!("expected a number for the file number: {}", v)))
}

/// Пясъчник по подразбиране за файлов I/O.
///
/// `$TEMP/vba_sandbox` — така VBA код не може да пипа файловете на
/// потребителя. Excel прави същото, когато макросите са блокирани.
pub fn default_sandbox() -> std::path::PathBuf {
    let base = std::env::temp_dir();
    base.join("vba_sandbox")
}

// ---------------------------------------------------------------------------
// Binary конверсии (Get # / Put #)
// ---------------------------------------------------------------------------

/// Кой `BinType` съответства на стойност (когато няма `Dim` декларация).
///
/// Измерено: `Put #f, , "ABCDE"` пише 5 байта; `Put #f, , 42` пише 4
/// (Long); `Put #f, , 1.5` пише 8 (Double); `Put #f, , True` пише 2.
pub fn bin_type_of_value(v: &VbaValue) -> BinType {
    match v {
        VbaValue::Int(_) => BinType::Long,
        VbaValue::Float(_) => BinType::Double,
        VbaValue::Bool(_) => BinType::Boolean,
        VbaValue::Date(_) => BinType::Date,
        VbaValue::Str(s) => BinType::FixedString(s.len()),
        _ => BinType::Long,
    }
}

/// Байтове → `VbaValue` според типа (little-endian, както в VBA).
pub fn bytes_to_value(buf: &[u8], ty: BinType) -> VbaValue {
    match ty {
        BinType::Byte => VbaValue::Int(buf.first().copied().unwrap_or(0) as i64),
        BinType::Integer => {
            let mut a = [0u8; 2];
            a.copy_from_slice(&buf[..2.min(buf.len())]);
            VbaValue::Int(i16::from_le_bytes(a) as i64)
        }
        BinType::Long => {
            let mut a = [0u8; 4];
            let n = 4.min(buf.len());
            a[..n].copy_from_slice(&buf[..n]);
            VbaValue::Int(i32::from_le_bytes(a) as i64)
        }
        BinType::Double => {
            let mut a = [0u8; 8];
            let n = 8.min(buf.len());
            a[..n].copy_from_slice(&buf[..n]);
            VbaValue::Float(f64::from_le_bytes(a))
        }
        BinType::Single => {
            let mut a = [0u8; 4];
            let n = 4.min(buf.len());
            a[..n].copy_from_slice(&buf[..n]);
            VbaValue::Float(f32::from_le_bytes(a) as f64)
        }
        BinType::Boolean => {
            let mut a = [0u8; 2];
            let n = 2.min(buf.len());
            a[..n].copy_from_slice(&buf[..n]);
            VbaValue::Bool(i16::from_le_bytes(a) != 0)
        }
        BinType::Date => {
            let mut a = [0u8; 8];
            let n = 8.min(buf.len());
            a[..n].copy_from_slice(&buf[..n]);
            VbaValue::Date(f64::from_le_bytes(a))
        }
        BinType::FixedString(n) => {
            let take = n.min(buf.len());
            let s = String::from_utf8_lossy(&buf[..take]).to_string();
            // VBA допълва с интервали при `String * N`, но при четене
            // връща точните байтове (без trim). Измерено: не тримваме.
            VbaValue::Str(s)
        }
    }
}

/// `VbaValue` → байтове според типа (little-endian, както в VBA).
pub fn value_to_bytes(v: &VbaValue, ty: BinType) -> Vec<u8> {
    match ty {
        BinType::Byte => vec![(v.as_int().unwrap_or(0) & 0xFF) as u8],
        BinType::Integer => (v.as_int().unwrap_or(0) as i16).to_le_bytes().to_vec(),
        BinType::Long => (v.as_int().unwrap_or(0) as i32).to_le_bytes().to_vec(),
        BinType::Double => v.as_number().unwrap_or(0.0).to_le_bytes().to_vec(),
        BinType::Single => (v.as_number().unwrap_or(0.0) as f32).to_le_bytes().to_vec(),
        BinType::Boolean => {
            let b = if v.as_bool() { -1i16 } else { 0i16 };
            b.to_le_bytes().to_vec()
        }
        BinType::Date => v.as_date_serial().unwrap_or(0.0).to_le_bytes().to_vec(),
        BinType::FixedString(n) => {
            let s = v.as_string();
            let mut out = vec![b' '; n];
            let bytes = s.as_bytes();
            let take = n.min(bytes.len());
            out[..take].copy_from_slice(&bytes[..take]);
            out
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Уникален пясъчник за всеки тест (за да не си пречат).
    fn sandbox(name: &str) -> PathBuf {
        let p = std::env::temp_dir().join(format!("vba_test_{}_{}", name, std::process::id()));
        let _ = fs::remove_dir_all(&p);
        let _ = fs::create_dir_all(&p);
        p
    }

    #[test]
    fn free_file_starts_at_one() {
        let mut ft = FileTable::new(sandbox("free1"));
        assert_eq!(ft.free_file(), 1);
        ft.open("a.txt", OpenMode::Output, 1).unwrap();
        assert_eq!(ft.free_file(), 2);
    }

    #[test]
    fn open_output_print_close_reads_back() {
        // Измерено в Excel: `Print #f, "A"; "B"` → "AB" (залепени).
        let mut ft = FileTable::new(sandbox("rt"));
        ft.open("t.txt", OpenMode::Output, 1).unwrap();
        ft.print(
            1,
            &[VbaValue::Str("A".into()), VbaValue::Str("B".into())],
            PrintSep::Newline,
        )
        .unwrap();
        ft.close(1).unwrap();

        ft.open("t.txt", OpenMode::Input, 2).unwrap();
        let line = ft.line_input(2).unwrap();
        assert_eq!(line, "AB", "`;` glues without a separator");
        assert!(ft.eof(2).unwrap());
    }

    #[test]
    fn write_quotes_strings_and_uses_hash_true() {
        // Измерено в Excel: `Write #f, "W1"; "W2"` → `"W1","W2"`
        //                    `Write #f, True`       → `#TRUE#`
        let mut ft = FileTable::new(sandbox("wr"));
        ft.open("w.txt", OpenMode::Output, 1).unwrap();
        ft.write(
            1,
            &[
                VbaValue::Str("W1".into()),
                VbaValue::Str("W2".into()),
                VbaValue::Int(42),
                VbaValue::Bool(true),
            ],
        )
        .unwrap();
        ft.close(1).unwrap();

        ft.open("w.txt", OpenMode::Input, 2).unwrap();
        let line = ft.line_input(2).unwrap();
        assert_eq!(line, "\"W1\",\"W2\",42,#TRUE#");
    }

    #[test]
    fn semicolon_trailing_keeps_same_line() {
        // Измерено в Excel: `Print #f, "P";` после `Print #f, "Q"` → "PQ"
        let mut ft = FileTable::new(sandbox("semi"));
        ft.open("s.txt", OpenMode::Output, 1).unwrap();
        ft.print(1, &[VbaValue::Str("P".into())], PrintSep::Semicolon)
            .unwrap();
        ft.print(1, &[VbaValue::Str("Q".into())], PrintSep::Newline)
            .unwrap();
        ft.close(1).unwrap();

        ft.open("s.txt", OpenMode::Input, 2).unwrap();
        assert_eq!(ft.line_input(2).unwrap(), "PQ");
    }

    #[test]
    fn append_adds_to_end() {
        let mut ft = FileTable::new(sandbox("app"));
        ft.open("a.txt", OpenMode::Output, 1).unwrap();
        ft.print(1, &[VbaValue::Str("base".into())], PrintSep::Newline)
            .unwrap();
        ft.close(1).unwrap();

        ft.open("a.txt", OpenMode::Append, 2).unwrap();
        ft.print(2, &[VbaValue::Str("added".into())], PrintSep::Newline)
            .unwrap();
        ft.close(2).unwrap();

        ft.open("a.txt", OpenMode::Input, 3).unwrap();
        assert_eq!(ft.line_input(3).unwrap(), "base");
        assert_eq!(ft.line_input(3).unwrap(), "added");
    }

    #[test]
    fn open_input_missing_file_is_err_53() {
        let mut ft = FileTable::new(sandbox("miss"));
        let err = ft
            .open("nope.txt", OpenMode::Input, 1)
            .expect_err("expected Err 53");
        let msg = format!("{}", err);
        assert!(msg.contains("Err#53"), "got: {}", msg);
    }

    #[test]
    fn open_already_open_is_err_55() {
        let mut ft = FileTable::new(sandbox("already"));
        ft.open("x.txt", OpenMode::Output, 1).unwrap();
        let err = ft
            .open("y.txt", OpenMode::Output, 1)
            .expect_err("expected Err 55");
        assert!(format!("{}", err).contains("Err#55"));
    }

    #[test]
    fn close_all_closes_everything() {
        let mut ft = FileTable::new(sandbox("closeall"));
        ft.open("a.txt", OpenMode::Output, 1).unwrap();
        ft.open("b.txt", OpenMode::Output, 2).unwrap();
        ft.close_all();
        assert_eq!(ft.free_file(), 1, "all file numbers are free again");
        assert!(ft.eof(1).is_err(), "closed file -> Err 52");
    }

    #[test]
    fn eof_and_lof_report_state() {
        let mut ft = FileTable::new(sandbox("eoflof"));
        ft.open("e.txt", OpenMode::Output, 1).unwrap();
        assert!(ft.eof(1).unwrap(), "new file is at EOF");
        assert_eq!(ft.lof(1).unwrap(), 0);
        ft.print(1, &[VbaValue::Str("abc".into())], PrintSep::Newline)
            .unwrap();
        assert_eq!(ft.lof(1).unwrap(), 5, "abc + CRLF");
        assert!(ft.eof(1).unwrap());
    }

    #[test]
    fn absolute_path_outside_sandbox_is_rejected() {
        let mut ft = FileTable::new(sandbox("escape"));
        let err = ft
            .dir(Some("C:\\Windows\\notepad.exe"))
            .expect_err("must be forbidden");
        assert!(format!("{}", err).contains("sandbox"), "got: {}", err);
    }

    #[test]
    fn format_print_parts_newline_vs_semicolon() {
        assert_eq!(
            format_print_parts(&[VbaValue::Int(1), VbaValue::Int(2)], PrintSep::Newline),
            "12\r\n"
        );
        assert_eq!(
            format_print_parts(&[VbaValue::Int(1), VbaValue::Int(2)], PrintSep::Semicolon),
            "12"
        );
    }

    #[test]
    fn format_write_value_types() {
        assert_eq!(format_write_value(&VbaValue::Int(42)), "42");
        assert_eq!(format_write_value(&VbaValue::Bool(true)), "#TRUE#");
        assert_eq!(format_write_value(&VbaValue::Bool(false)), "#FALSE#");
        assert_eq!(format_write_value(&VbaValue::Str("a".into())), "\"a\"");
        // Кавичка вътре в низа се удвоява.
        assert_eq!(
            format_write_value(&VbaValue::Str("he said \"hi\"".into())),
            "\"he said \"\"hi\"\"\""
        );
    }

    #[test]
    fn split_csv_parses_quoted_and_plain() {
        // Тестваме РЕАЛНИЯ токенизатор (read_input_token), не помощна функция.
        // Измерено форматите от Excel: "a,b",42,#TRUE#,"c""d"
        // ВАЖНО: Excel НЕ разбира удвоени кавички — тук също не ги разбираме.
        let data = b"\"a,b\",42,#TRUE#,\"c\"";
        let mut pos = 0;
        assert_eq!(
            read_input_token(data, &mut pos).unwrap(),
            Some(VbaValue::Str("a,b".into()))
        );
        assert_eq!(
            read_input_token(data, &mut pos).unwrap(),
            Some(VbaValue::Int(42))
        );
        assert_eq!(
            read_input_token(data, &mut pos).unwrap(),
            Some(VbaValue::Bool(true))
        );
        assert_eq!(
            read_input_token(data, &mut pos).unwrap(),
            Some(VbaValue::Str("c".into()))
        );
        assert_eq!(
            read_input_token(data, &mut pos).unwrap(),
            None,
            "end of stream"
        );
    }

    // --- Open For Binary: НЕ трие файла (измерено, ProbeBinaryOpen.bas) -----

    /// **Измерено (ProbeBinaryOpen.bas, T2+T3):** `Open For Binary` **ЗАПАЗВА**
    /// съдържанието. `Put Double` (8 байта) → `Put Long` (4 байта) → `LOF`
    /// остава **8**, не 4.
    ///
    /// В Excel прочетеното като `Double` е `1.50000000000001` — новите 4
    /// байта (Long 42) + старите 4 (от Double 1.5). Значи `Put` пише на
    /// позицията и **НЕ съкращава** файла.
    #[test]
    fn binary_does_not_truncate_existing_file() {
        let mut ft = FileTable::new(sandbox("bin_keep"));

        // Създаваме файл с Output и пишем Double (8 байта).
        ft.open("b.dat", OpenMode::Output, 1).unwrap();
        ft.put(1, None, &VbaValue::Float(1.5), Some(BinType::Double))
            .unwrap();
        ft.close(1).unwrap();
        assert_eq!(ft.file_len("b.dat").unwrap(), 8);

        // Отваряме отново Binary и пишем Long (4 байта).
        ft.open("b.dat", OpenMode::Binary, 2).unwrap();
        ft.put(2, None, &VbaValue::Int(42), Some(BinType::Long))
            .unwrap();
        // LOF остава 8 — файлът НЕ е съкратен.
        assert_eq!(ft.lof(2).unwrap(), 8, "Binary does not truncate");
        ft.close(2).unwrap();
        assert_eq!(ft.file_len("b.dat").unwrap(), 8);

        // Прочетеното като Double е смес от нови и стари байтове:
        // `Double 1.5` = 00 00 00 00 00 00 F8 3F (LE)
        // `Long 42`    = 2A 00 00 00
        // След Put:      2A 00 00 00 00 00 F8 3F = 1.5000000000000093
        // Измерено в Excel: `1.50000000000001` — същото число.
        ft.open("b.dat", OpenMode::Binary, 3).unwrap();
        let got = ft.get(3, None, "x", Some(BinType::Double)).unwrap();
        let d = got.as_number().unwrap();
        assert!(
            (d - 1.5).abs() < 1e-12,
            "mix of Long 42 + old Double 1.5 (approx 1.5000000000000093), got {}",
            d
        );
        assert!(
            d != 1.5,
            "must not be EXACTLY 1.5 - the bytes are mixed (measured in Excel: 1.50000000000001)"
        );
    }

    /// **Измерено (ProbeBinaryOpen.bas, T6):** `Open For Output` **ТРИЕ**
    /// съдържанието (LOF става 0).
    #[test]
    fn output_truncates_existing_file() {
        let mut ft = FileTable::new(sandbox("out_trunc"));
        ft.open("o.txt", OpenMode::Binary, 1).unwrap();
        ft.put(1, None, &VbaValue::Float(1.5), Some(BinType::Double))
            .unwrap();
        ft.close(1).unwrap();
        assert_eq!(ft.file_len("o.txt").unwrap(), 8);

        ft.open("o.txt", OpenMode::Output, 2).unwrap();
        ft.close(2).unwrap();
        assert_eq!(ft.file_len("o.txt").unwrap(), 0, "Output truncates");
    }

    /// **Измерено (ProbeBinaryOpen.bas, T5):** `Binary` на **нов** файл го
    /// създава (`err=0`, `lof=0`, `Dir` го вижда).
    #[test]
    fn binary_creates_missing_file() {
        let mut ft = FileTable::new(sandbox("bin_new"));
        ft.open("new.dat", OpenMode::Binary, 1).unwrap();
        assert_eq!(ft.lof(1).unwrap(), 0);
        assert_eq!(ft.dir(Some("new.dat")).unwrap(), "new.dat");
        ft.close(1).unwrap();
        assert_eq!(ft.file_len("new.dat").unwrap(), 0);
    }

    // --- Kill и FileLen: измерено в Excel (ProbeKill, ProbeFileLenMissing) ---

    /// **Измерено (ProbeKill.bas):** `Kill` на съществуващ затворен файл работи.
    #[test]
    fn kill_removes_existing_file() {
        let mut ft = FileTable::new(sandbox("kill_ok"));
        ft.open("k.txt", OpenMode::Output, 1).unwrap();
        ft.print(1, &[VbaValue::Str("x".into())], PrintSep::Newline)
            .unwrap();
        ft.close(1).unwrap();
        assert!(ft.dir(Some("k.txt")).unwrap() == "k.txt");
        ft.kill("k.txt").unwrap();
        assert_eq!(ft.dir(Some("k.txt")).unwrap(), "", "the file is deleted");
    }

    /// **Измерено (ProbeKill.bas):** `Kill` на несъществуващ → **Err 53**.
    #[test]
    fn kill_missing_file_is_err_53() {
        let ft = FileTable::new(sandbox("kill_53"));
        let err = ft.kill("nope.txt").expect_err("expected Err 53");
        assert!(format!("{}", err).contains("Err#53"), "got: {}", err);
    }

    /// **Измерено (ProbeKill.bas, ключово!):** `Kill` на **ОТВОРЕН** файл →
    /// **Err 55** (`File already open`).
    ///
    /// Без тази проверка Windows дава сурова I/O грешка вместо VBA код.
    #[test]
    fn kill_open_file_is_err_55() {
        let mut ft = FileTable::new(sandbox("kill_55"));
        ft.open("locked.txt", OpenMode::Output, 1).unwrap();
        ft.print(1, &[VbaValue::Str("x".into())], PrintSep::Newline)
            .unwrap();
        let err = ft.kill("locked.txt").expect_err("expected Err 55");
        assert!(format!("{}", err).contains("Err#55"), "got: {}", err);
        // След Close работи.
        ft.close(1).unwrap();
        ft.kill("locked.txt").unwrap();
    }

    /// **Измерено (ProbeFileLenMissing.bas):** `FileLen` на липсващ файл →
    /// **Err 76** (не тихо `0`!).
    #[test]
    fn file_len_missing_is_err_76() {
        let ft = FileTable::new(sandbox("flen76"));
        let err = ft.file_len("nope.txt").expect_err("expected Err 76");
        assert!(format!("{}", err).contains("Err#76"), "got: {}", err);
    }

    /// `Close` без номер, когато нищо не е отворено → без грешка.
    /// **Измерено (ProbeWhyHang.bas, T2):** работи.
    #[test]
    fn close_all_with_nothing_open_is_ok() {
        let mut ft = FileTable::new(sandbox("close_none"));
        ft.close_all(); // не трябва да паникьосва
        assert_eq!(ft.free_file(), 1);
    }

    /// **Измерено (ProbeWhyHang.bas, T4):** `Close` без номер след
    /// `Open For Output` записва файла.
    #[test]
    fn close_all_persists_data() {
        let mut ft = FileTable::new(sandbox("close_persist"));
        ft.open("c.txt", OpenMode::Output, 1).unwrap();
        ft.print(1, &[VbaValue::Str("x".into())], PrintSep::Newline)
            .unwrap();
        ft.close_all();
        // 1 (x) + CRLF = 3 байта
        assert_eq!(ft.file_len("c.txt").unwrap(), 3);
    }

    // --- Input # многоредови записи (измерено в Excel, ProbeInput.bas) -------

    /// **Измерено (ProbeEof.bas, T1/T2):** след прочитане на единствения ред
    /// `EOF` става `True` — и при `Line Input`, и при `Input #`.
    #[test]
    fn eof_true_after_reading_the_only_line() {
        let mut ft = FileTable::new(sandbox("eof_t1"));
        ft.open("f.txt", OpenMode::Output, 1).unwrap();
        ft.print(1, &[VbaValue::Str("only".into())], PrintSep::Newline)
            .unwrap();
        ft.close(1).unwrap();

        ft.open("f.txt", OpenMode::Input, 2).unwrap();
        assert!(!ft.eof(2).unwrap(), "before reading");
        let _ = ft.line_input(2).unwrap();
        assert!(ft.eof(2).unwrap(), "after Line Input");
        ft.close(2).unwrap();

        ft.open("f.txt", OpenMode::Input, 3).unwrap();
        assert!(!ft.eof(3).unwrap());
        let _ = ft.input_values(3, 1).unwrap();
        assert!(ft.eof(3).unwrap(), "after Input #");
    }

    /// **Измерено (ProbeEof.bas, T5):** два реда — `EOF=False` след първия,
    /// `True` след втория.
    #[test]
    fn eof_false_after_first_of_two_lines() {
        let mut ft = FileTable::new(sandbox("eof_t5"));
        ft.open("f.txt", OpenMode::Output, 1).unwrap();
        ft.write(1, &[VbaValue::Str("r1".into())]).unwrap();
        ft.write(1, &[VbaValue::Str("r2".into())]).unwrap();
        ft.close(1).unwrap();

        ft.open("f.txt", OpenMode::Input, 2).unwrap();
        let v = ft.input_values(2, 1).unwrap();
        assert_eq!(v[0], VbaValue::Str("r1".into()));
        assert!(!ft.eof(2).unwrap(), "there is a second line -> NOT EOF");
        let v = ft.input_values(2, 1).unwrap();
        assert_eq!(v[0], VbaValue::Str("r2".into()));
        assert!(ft.eof(2).unwrap(), "after the second line -> EOF");
    }

    /// **Измерено (ProbeEof.bas, T6):** `Print #f, ""` пише `\r\n`, което е
    /// ПРАЗЕН РЕД — `Line Input` го вижда.
    ///
    /// File: `a\r\n` + `\r\n` + `b\r\n` → три реда: `a`, ``, `b`.
    #[test]
    fn line_input_sees_empty_line_from_print_empty_string() {
        let mut ft = FileTable::new(sandbox("eof_t6"));
        ft.open("f.txt", OpenMode::Output, 1).unwrap();
        ft.print(1, &[VbaValue::Str("a".into())], PrintSep::Newline)
            .unwrap();
        ft.print(1, &[VbaValue::Str("".into())], PrintSep::Newline)
            .unwrap();
        ft.print(1, &[VbaValue::Str("b".into())], PrintSep::Newline)
            .unwrap();
        ft.close(1).unwrap();

        ft.open("f.txt", OpenMode::Input, 2).unwrap();
        assert_eq!(ft.line_input(2).unwrap(), "a");
        assert_eq!(ft.line_input(2).unwrap(), "", "empty line");
        assert_eq!(ft.line_input(2).unwrap(), "b");
        assert!(ft.eof(2).unwrap());
    }

    /// **Измерено (ProbeEof.bas, T3):** `Print #f, "x";` + `Print #f, ""`
    /// дава `x\r\n` — ЕДИН ред (защото `;` не слага нов ред).
    #[test]
    fn trailing_semicolon_glues_empty_next_print_into_same_line() {
        let mut ft = FileTable::new(sandbox("eof_t3"));
        ft.open("f.txt", OpenMode::Output, 1).unwrap();
        ft.print(1, &[VbaValue::Str("line1".into())], PrintSep::Semicolon)
            .unwrap();
        ft.print(1, &[VbaValue::Str("".into())], PrintSep::Newline)
            .unwrap();
        ft.print(1, &[VbaValue::Str("line3".into())], PrintSep::Newline)
            .unwrap();
        ft.close(1).unwrap();

        ft.open("f.txt", OpenMode::Input, 2).unwrap();
        assert_eq!(ft.line_input(2).unwrap(), "line1");
        assert_eq!(ft.line_input(2).unwrap(), "line3", "only 2 lines");
        assert!(ft.eof(2).unwrap());
    }

    /// **Измерено (ProbeEof.bas, T4):** празен файл → `EOF=True`.
    #[test]
    fn empty_file_is_eof_immediately() {
        let mut ft = FileTable::new(sandbox("eof_t4"));
        ft.open("f.txt", OpenMode::Output, 1).unwrap();
        ft.close(1).unwrap();
        ft.open("f.txt", OpenMode::Input, 2).unwrap();
        assert!(ft.eof(2).unwrap());
    }

    /// **Измерено (T2):** `Input #f, x, y, z` на файл с два реда
    /// `"a1","b1"` ⏎ `"a2","b2"` → `x=a1, y=b1, z=a2` (прескача реда!).
    #[test]
    fn input_reads_across_lines_like_excel() {
        let mut ft = FileTable::new(sandbox("mline"));
        ft.open("f.txt", OpenMode::Output, 1).unwrap();
        ft.write(1, &[VbaValue::Str("a1".into()), VbaValue::Str("b1".into())])
            .unwrap();
        ft.write(1, &[VbaValue::Str("a2".into()), VbaValue::Str("b2".into())])
            .unwrap();
        ft.close(1).unwrap();

        ft.open("f.txt", OpenMode::Input, 2).unwrap();
        let v = ft.input_values(2, 3).unwrap();
        assert_eq!(v[0], VbaValue::Str("a1".into()));
        assert_eq!(v[1], VbaValue::Str("b1".into()));
        assert_eq!(v[2], VbaValue::Str("a2".into()), "skips to the second line");
    }

    /// **Измерено (T3):** 4 стойности от 2 реда → всичките 4.
    #[test]
    fn input_reads_four_values_from_two_lines() {
        let mut ft = FileTable::new(sandbox("mline4"));
        ft.open("f.txt", OpenMode::Output, 1).unwrap();
        ft.write(1, &[VbaValue::Str("a1".into()), VbaValue::Str("b1".into())])
            .unwrap();
        ft.write(1, &[VbaValue::Str("a2".into()), VbaValue::Str("b2".into())])
            .unwrap();
        ft.close(1).unwrap();

        ft.open("f.txt", OpenMode::Input, 2).unwrap();
        let v = ft.input_values(2, 4).unwrap();
        assert_eq!(
            v,
            vec![
                VbaValue::Str("a1".into()),
                VbaValue::Str("b1".into()),
                VbaValue::Str("a2".into()),
                VbaValue::Str("b2".into()),
            ]
        );
    }

    /// **Измерено (T6):** четене след края → **Err 62**.
    #[test]
    fn input_past_eof_is_err_62() {
        let mut ft = FileTable::new(sandbox("eof62"));
        ft.open("f.txt", OpenMode::Output, 1).unwrap();
        ft.write(1, &[VbaValue::Str("only".into())]).unwrap();
        ft.close(1).unwrap();

        ft.open("f.txt", OpenMode::Input, 2).unwrap();
        assert_eq!(
            ft.input_values(2, 1).unwrap(),
            vec![VbaValue::Str("only".into())]
        );
        let err = ft.input_values(2, 1).expect_err("expected Err 62");
        assert!(format!("{}", err).contains("Err#62"), "got: {}", err);
    }

    /// **Измерено (T4, T7):** типизация — числа, bool от `Print #` и `Write #`.
    #[test]
    fn input_parses_types_like_excel() {
        let mut ft = FileTable::new(sandbox("itypes"));
        ft.open("f.txt", OpenMode::Output, 1).unwrap();
        ft.write(
            1,
            &[
                VbaValue::Int(42),
                // НЕ `3.14`: clippy `approx_constant` е deny и приема всяко
                // число, близко до PI, за грешка. `2.75` е точно представим
                // в двоично и не е константа.
                VbaValue::Float(2.75),
                VbaValue::Bool(true),
            ],
        )
        .unwrap();
        ft.close(1).unwrap();

        ft.open("f.txt", OpenMode::Input, 2).unwrap();
        let v = ft.input_values(2, 3).unwrap();
        assert_eq!(v[0], VbaValue::Int(42));
        assert_eq!(v[1], VbaValue::Float(2.75));
        assert_eq!(v[2], VbaValue::Bool(true));
    }

    /// **Измерено (T8):** `a,,c` → `a`, `` (празно), `c`.
    #[test]
    fn input_keeps_empty_field() {
        let mut ft = FileTable::new(sandbox("iempty"));
        ft.open("f.txt", OpenMode::Output, 1).unwrap();
        ft.print(1, &[VbaValue::Str("a,,c".into())], PrintSep::Newline)
            .unwrap();
        ft.close(1).unwrap();

        ft.open("f.txt", OpenMode::Input, 2).unwrap();
        let v = ft.input_values(2, 3).unwrap();
        assert_eq!(v[0], VbaValue::Str("a".into()));
        assert_eq!(v[1], VbaValue::Str("".into()), "empty field");
        assert_eq!(v[2], VbaValue::Str("c".into()));
    }

    /// **Измерено (T9):** `"  padded  , x "` → `padded`, `x` (тримва).
    #[test]
    fn input_trims_whitespace() {
        let mut ft = FileTable::new(sandbox("itrim"));
        ft.open("f.txt", OpenMode::Output, 1).unwrap();
        ft.print(
            1,
            &[VbaValue::Str("  padded  , x ".into())],
            PrintSep::Newline,
        )
        .unwrap();
        ft.close(1).unwrap();

        ft.open("f.txt", OpenMode::Input, 2).unwrap();
        let v = ft.input_values(2, 2).unwrap();
        assert_eq!(v[0], VbaValue::Str("padded".into()));
        assert_eq!(v[1], VbaValue::Str("x".into()));
    }

    /// **Измерено (T10):** `Input #` НЕ разбира удвоени кавички.
    /// `"he said ""hi"""` → `he said ` и после `hi` като отделен токен.
    #[test]
    fn input_does_not_understand_doubled_quotes_like_excel() {
        let mut ft = FileTable::new(sandbox("iquote"));
        ft.open("f.txt", OpenMode::Output, 1).unwrap();
        ft.write(
            1,
            &[
                VbaValue::Str("he said \"hi\"".into()),
                VbaValue::Str("ok".into()),
            ],
        )
        .unwrap();
        ft.close(1).unwrap();

        ft.open("f.txt", OpenMode::Input, 2).unwrap();
        let v = ft.input_values(2, 2).unwrap();
        // Excel дава: a="he said " (с интервала), b="hi" — НЕ целия низ.
        assert_eq!(v[0], VbaValue::Str("he said ".into()));
        assert_eq!(v[1], VbaValue::Str("hi".into()));
    }

    #[test]
    fn sandbox_is_created() {
        let p = sandbox("created");
        let _ft = FileTable::new(&p);
        assert!(p.exists());
    }

    /// Измерено в реален Excel (ProbeFileLen.bas): `FileLen` работи
    /// коректно и след `Close`. `Print #` добавя CRLF, затова "12345" дава 7.
    ///
    /// Мистерията от първия probe (FileLen = 0) беше **ред на операциите**:
    /// `FileLen` се викаше, докато файлът беше отворен за Output (празен).
    #[test]
    fn file_len_matches_excel_measurements() {
        let mut ft = FileTable::new(sandbox("flen"));

        ft.open("x.txt", OpenMode::Output, 1).unwrap();
        ft.print(1, &[VbaValue::Str("12345".into())], PrintSep::Newline)
            .unwrap();
        ft.close(1).unwrap();
        assert_eq!(ft.file_len("x.txt").unwrap(), 7, "12345 + CRLF");

        ft.open("x.txt", OpenMode::Input, 2).unwrap();
        assert_eq!(ft.lof(2).unwrap(), 7);
        assert_eq!(ft.file_len("x.txt").unwrap(), 7);
        ft.close(2).unwrap();
        assert_eq!(ft.file_len("x.txt").unwrap(), 7);

        ft.open("x.txt", OpenMode::Output, 3).unwrap();
        ft.print(3, &[VbaValue::Str("ab".into())], PrintSep::Newline)
            .unwrap();
        ft.close(3).unwrap();
        assert_eq!(ft.file_len("x.txt").unwrap(), 4, "ab + CRLF (overwrite)");

        ft.open("x.txt", OpenMode::Append, 4).unwrap();
        ft.print(4, &[VbaValue::Str("cd".into())], PrintSep::Newline)
            .unwrap();
        ft.close(4).unwrap();
        assert_eq!(ft.file_len("x.txt").unwrap(), 8, "ab+cd + 2x CRLF");
    }

    #[test]
    fn dir_returns_file_name() {
        // Измерено: `Dir("...\vba_flen.txt")` → "vba_flen.txt"
        let mut ft = FileTable::new(sandbox("dirname"));
        ft.open("y.txt", OpenMode::Output, 1).unwrap();
        ft.close(1).unwrap();
        assert_eq!(ft.dir(Some("y.txt")).unwrap(), "y.txt");
        assert_eq!(
            ft.dir(Some("nope.txt")).unwrap(),
            "",
            "missing -> empty string"
        );
    }

    // -------------------------------------------------------------------
    // Свободен режим (`--sandbox off`)
    //
    // Тези тестове отговарят на въпроса „може ли емулаторът да е среда за
    // самостоятелни приложения?“. Те НЕ пипат реални потребителски файлове:
    // работят в собствена папка и я трият след себе си.
    // -------------------------------------------------------------------

    #[test]
    fn restricted_mode_is_the_default() {
        // Защитата не бива да е opt-in: `FileTable::new` (default пътят) е
        // ограничен. Ако някой обърне флага по подразбиране, този тест пада.
        let ft = FileTable::new(sandbox("def_restricted"));
        assert!(ft.is_restricted(), "default must be the sandboxed mode");
    }

    #[test]
    fn unrestricted_mode_allows_absolute_paths_outside() {
        let dir = sandbox("free_abs");
        let mut ft = FileTable::unrestricted(&dir);
        assert!(!ft.is_restricted());

        // Абсолютен път извън началната директория: в ограничен режим това е
        // Err 52; тук трябва да мине.
        let outside = std::env::temp_dir().join(format!(
            "vba_free_outside_{}_{}.txt",
            std::process::id(),
            "abs"
        ));
        ft.open(&outside.to_string_lossy(), OpenMode::Output, 1)
            .expect("absolute path must be allowed when unrestricted");
        ft.print(1, &[VbaValue::Str("hello".into())], PrintSep::Newline)
            .unwrap();
        ft.close(1).unwrap();
        assert!(outside.exists(), "file must really be written outside");
        let body = fs::read_to_string(&outside).unwrap();
        assert_eq!(body.trim_end(), "hello");
        let _ = fs::remove_file(&outside);
    }

    #[test]
    fn unrestricted_still_rejects_outside_in_restricted_mode() {
        // Контраст на горния тест: същият абсолютен път в ограничен режим.
        let mut ft = FileTable::new(sandbox("still_confined"));
        let outside = std::env::temp_dir().join("vba_should_not_matter.txt");
        let err = ft
            .dir(Some(&outside.to_string_lossy()))
            .expect_err("restricted mode must reject absolute paths outside");
        assert!(format!("{}", err).contains("Err#52"), "got: {}", err);
    }

    #[test]
    fn ch_dir_changes_cur_dir_only_when_unrestricted() {
        let base = sandbox("chdir_base");
        let sub = base.join("sub");
        fs::create_dir_all(&sub).unwrap();

        // Ограничен режим: no-op (защита).
        let mut confined = FileTable::new(&base);
        confined.ch_dir(&sub.to_string_lossy()).unwrap();
        assert_eq!(confined.cur_dir(), base.as_path(), "ChDir is a no-op");

        // Свободен режим: работи като в Excel.
        let mut free = FileTable::unrestricted(&base);
        free.ch_dir(&sub.to_string_lossy()).unwrap();
        assert_eq!(
            fs::canonicalize(free.cur_dir()).unwrap(),
            fs::canonicalize(&sub).unwrap()
        );
    }

    #[test]
    fn ch_dir_missing_directory_is_err_76() {
        let mut ft = FileTable::unrestricted(sandbox("chdir_missing"));
        let err = ft
            .ch_dir("/no/such/dir/at/all")
            .expect_err("expected Err 76");
        assert!(format!("{}", err).contains("Err#76"), "got: {}", err);
    }

    #[test]
    fn relative_paths_follow_ch_dir() {
        // След `ChDir sub` относителният път отива в sub — както в Excel.
        let base = sandbox("rel_chdir");
        let sub = base.join("sub");
        fs::create_dir_all(&sub).unwrap();

        let mut ft = FileTable::unrestricted(&base);
        ft.ch_dir("sub").unwrap();
        ft.open("inside.txt", OpenMode::Output, 1).unwrap();
        ft.print(1, &[VbaValue::Str("x".into())], PrintSep::Newline)
            .unwrap();
        ft.close(1).unwrap();

        assert!(sub.join("inside.txt").exists(), "file must land in sub/");
        assert!(!base.join("inside.txt").exists(), "not in the parent");
    }

    #[test]
    fn environ_temp_is_real_only_when_unrestricted() {
        let dir = sandbox("env_temp");

        // Ограничен режим: TEMP се пренасочва към пясъчника (защита).
        let confined = FileTable::new(&dir);
        assert_eq!(
            confined.environ("TEMP"),
            dir.to_string_lossy(),
            "restricted TEMP must be the sandbox"
        );

        // Свободен режим: истинската стойност, както в Excel.
        let free = FileTable::unrestricted(&dir);
        let real = std::env::var("TEMP")
            .or_else(|_| std::env::var("TMP"))
            .unwrap_or_default();
        if !real.is_empty() {
            assert_eq!(free.environ("TEMP"), real, "unrestricted TEMP is real");
        }
    }

    #[test]
    fn unrestricted_kill_deletes_absolute_file() {
        // `Kill` е най-опасната операция — доказваме, че работи извън пясъчника.
        let dir = sandbox("free_kill");
        let outside =
            std::env::temp_dir().join(format!("vba_free_kill_{}.txt", std::process::id()));
        fs::write(&outside, b"x").unwrap();
        assert!(outside.exists());

        // `kill` взема `&self` — не трябва `mut`.
        let ft = FileTable::unrestricted(&dir);
        ft.kill(&outside.to_string_lossy()).unwrap();
        assert!(!outside.exists(), "Kill must remove the file");
    }
}
