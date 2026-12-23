//! Дати по VBA / OLE Automation семантика.
//!
//! **Ключова идея:** VBA `Date` е `Double`, в който:
//! - цялата част = брой дни от **1899-12-30** (така наречената OLE Automation epoch);
//! - дробната част = частта от денонощието (0.0 = полунощ, 0.5 = обяд);
//! - отрицателните стойности са дати **преди** 1899-12-30.
//!
//! Това е 1:1 с това, което получаваш в реален VBA при `CDbl(Now)` и което
//! `Range.Value` връща за клетка с дата. Затова всички изчисления тук работят
//! върху серийни номера.
//!
//! Конверсията е **proleptic Gregorian** (валидна и преди 1582), което е достатъчно
//! за бизнес/данъчни изчисления. Няма външни зависимости.

use std::fmt;

/// Epoch-ът на OLE Automation: 1899-12-30 (serial = 0.0).
/// `1.0` = 1899-12-31, `2.0` = 1900-01-01.
pub const OLE_EPOCH_YMD: (i64, i64, i64) = (1899, 12, 30);

/// Една дата/време, разглобена на компоненти (за показване и изчисления).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DateTimeParts {
    pub year: i64,
    pub month: i64,
    pub day: i64,
    pub hour: i64,
    pub minute: i64,
    pub second: i64,
}

impl DateTimeParts {
    pub fn date_only(&self) -> DateTimeParts {
        DateTimeParts {
            hour: 0,
            minute: 0,
            second: 0,
            ..*self
        }
    }
}

// ---------------------------------------------------------------------------
// Календарни помощни (proleptic Gregorian)
// ---------------------------------------------------------------------------

/// Високосна ли е годината (Gregorian правило).
pub fn is_leap_year(year: i64) -> bool {
    (year % 4 == 0 && year % 100 != 0) || year % 400 == 0
}

/// Брой дни в месеца.
pub fn days_in_month(year: i64, month: i64) -> i64 {
    match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 => {
            if is_leap_year(year) {
                29
            } else {
                28
            }
        }
        _ => 30,
    }
}

/// Дни от 0001-01-01 до `y-m-d` (Howard Hinnant алгоритъм, `days_from_civil`).
///
/// Работи за всяка година, включително отрицателни — важно за serial < 0.
fn days_from_civil(y: i64, m: i64, d: i64) -> i64 {
    let y = if m <= 2 { y - 1 } else { y };
    let era = if y >= 0 { y } else { y - 399 } / 400;
    let yoe = y - era * 400; // [0, 399]
    let mp = (m + 9) % 12; // March=0 .. February=11
    let doy = (153 * mp + 2) / 5 + d - 1; // [0, 365]
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy; // [0, 146096]
    era * 146097 + doe - 719468
}

/// Обратно на `days_from_civil` — `civil_from_days`.
fn civil_from_days(z: i64) -> (i64, i64, i64) {
    let z = z + 719468;
    let era = if z >= 0 { z } else { z - 146096 } / 146097;
    let doe = z - era * 146097; // [0, 146096]
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146096) / 365; // [0, 399]
    let y = yoe + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100); // [0, 365]
    let mp = (5 * doy + 2) / 153; // [0, 11]
    let d = doy - (153 * mp + 2) / 5 + 1; // [1, 31]
    let m = if mp < 10 { mp + 3 } else { mp - 9 }; // [1, 12]
    (if m <= 2 { y + 1 } else { y }, m, d)
}

/// Сериен номер на цяла дата (без време) по OLE Automation.
pub fn date_serial(year: i64, month: i64, day: i64) -> f64 {
    let epoch_days = days_from_civil(OLE_EPOCH_YMD.0, OLE_EPOCH_YMD.1, OLE_EPOCH_YMD.2);
    (days_from_civil(year, month, day) - epoch_days) as f64
}

/// Сериен номер с време. `second` може да е дробна (за Timer).
pub fn datetime_serial(
    year: i64,
    month: i64,
    day: i64,
    hour: i64,
    minute: i64,
    second: f64,
) -> f64 {
    let days = date_serial(year, month, day);
    let fraction = (hour as f64 * 3600.0 + minute as f64 * 60.0 + second) / 86400.0;
    days + fraction
}

/// Разглобява сериен номер на компоненти.
///
/// Закръгляме до най-близката секунда (както VBA прави при показване) и после
/// нормализираме, за да не се получава `23:59:60`.
pub fn parts_from_serial(serial: f64) -> DateTimeParts {
    if !serial.is_finite() {
        return DateTimeParts {
            year: 1899,
            month: 12,
            day: 30,
            hour: 0,
            minute: 0,
            second: 0,
        };
    }
    // Закръгляме до секунда, за да избегнем floating-point drift (0.49999999).
    let total_seconds = (serial * 86400.0).round();
    let day_shift = (total_seconds / 86400.0).floor();
    let secs_in_day = (total_seconds - day_shift * 86400.0) as i64;

    let epoch_days = days_from_civil(OLE_EPOCH_YMD.0, OLE_EPOCH_YMD.1, OLE_EPOCH_YMD.2);
    let (year, month, day) = civil_from_days(epoch_days + day_shift as i64);

    let hour = secs_in_day / 3600;
    let minute = (secs_in_day % 3600) / 60;
    let second = secs_in_day % 60;

    DateTimeParts {
        year,
        month,
        day,
        hour,
        minute,
        second,
    }
}

/// Ден от седмицата по VBA (`vbSunday = 1` … `vbSaturday = 7`).
///
/// serial 2 (1900-01-01) е понеделник в proleptic Gregorian →
/// `(2 + 6) % 7 + 1 = 2` (vbMonday). Проверено с unit тест.
pub fn weekday_sunday1(serial_date: f64) -> i64 {
    let days = serial_date.floor() as i64;
    // serial 0 (1899-12-30) = събота. Sunday=1 → offset 6.
    (days + 6).rem_euclid(7) + 1
}

// ---------------------------------------------------------------------------
// Показване и форматиране
// ---------------------------------------------------------------------------

impl fmt::Display for DateTimeParts {
    /// VBA-подобен изход: датата `dd.mm.yyyy`, а времето само ако не е полунощ.
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(f, "{:02}.{:02}.{:04}", self.day, self.month, self.year)?;
        if self.hour != 0 || self.minute != 0 || self.second != 0 {
            write!(f, " {:02}:{:02}:{:02}", self.hour, self.minute, self.second)?;
        }
        Ok(())
    }
}

/// VBA-подобно `as_string` за `Date`: `dd.mm.yyyy`, с време ако не е полунощ.
pub fn display_from_serial(serial: f64) -> String {
    parts_from_serial(serial).to_string()
}

pub fn month_name_full(month: i64) -> &'static str {
    const N: [&str; 12] = [
        "January",
        "February",
        "March",
        "April",
        "May",
        "June",
        "July",
        "August",
        "September",
        "October",
        "November",
        "December",
    ];
    N.get((month - 1).clamp(0, 11) as usize)
        .copied()
        .unwrap_or("")
}

pub fn month_name_short(month: i64) -> &'static str {
    const N: [&str; 12] = [
        "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
    ];
    N.get((month - 1).clamp(0, 11) as usize)
        .copied()
        .unwrap_or("")
}

pub fn weekday_name_full(weekday1: i64) -> &'static str {
    const N: [&str; 7] = [
        "Sunday",
        "Monday",
        "Tuesday",
        "Wednesday",
        "Thursday",
        "Friday",
        "Saturday",
    ];
    N.get(((weekday1 - 1).rem_euclid(7)) as usize)
        .copied()
        .unwrap_or("")
}

pub fn weekday_name_short(weekday1: i64) -> &'static str {
    const N: [&str; 7] = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
    N.get(((weekday1 - 1).rem_euclid(7)) as usize)
        .copied()
        .unwrap_or("")
}

/// `Format` за дата/време: поддържа най-честите VBA токени.
///
/// - `yyyy` / `yy` — година
/// - `mmmm` / `mmm` / `mm` / `m` — месец (име / кратко име / 2 цифри / 1–2 цифри)
/// - `dddd` / `ddd` / `dd` / `d` — ден от седмицата / ден от месеца
/// - `hh` / `h` — час; `nn` / `n` — минути; `ss` / `s` — секунди
/// - `AM/PM` — 12-часов формат
///
/// `m` след час (`h`) се тълкува като минути, както в VBA (`h:mm`).
pub fn format_date_serial(serial: f64, fmt: &str) -> String {
    format_date_serial_checked(serial, fmt).unwrap_or_else(|| fmt.to_string())
}

/// Като [`format_date_serial`], но връща `None`, когато форматът няма
/// **нито един** date/time токен.
///
/// Защо е нужно: `Format(45366, "yyyy-mm-dd")` в Excel дава дата, но
/// `Format(45366, "#,##0.00")` дава число. Трябва да се реши по факт —
/// има ли форматът токен — а не с евристика по букви. Преди тук имаше
/// `looks_like_date_format`, който изискваше **двойни** букви (`dd`, `mm`),
/// за да не хване `"Long Date"`; затова `Format(45366, "d")` и
/// `Format(45366, "mm")` връщаха числото вместо дата.
///
/// Измерено в реален Excel 16.0:
///
/// | Формат | Excel |
/// |---|---|
/// | `Format(45366, "d")` | `15` |
/// | `Format(45366, "mm")` | `03` |
/// | `Format(45366, "yyyy-mm-dd")` | `2024-03-15` |
/// | `Format(1234.5, "#,##0.00")` | `1,234.50` |
pub fn format_date_serial_checked(serial: f64, fmt: &str) -> Option<String> {
    let p = parts_from_serial(serial);
    let has_ampm = fmt.to_uppercase().contains("AM/PM");
    let hour12 = if has_ampm {
        match p.hour {
            0 => 12,
            h if h > 12 => h - 12,
            h => h,
        }
    } else {
        p.hour
    };

    let chars: Vec<char> = fmt.chars().collect();
    let mut out = String::new();
    let mut i = 0;
    let mut seen_hour = false;
    // `true` щом срещнем поне един date/time токен — от това зависи дали
    // това е date формат.
    let mut found_token = false;
    while i < chars.len() {
        let rest_lower: String = chars[i..].iter().collect::<String>().to_lowercase();
        if rest_lower.starts_with("am/pm") {
            out.push_str(if p.hour < 12 { "AM" } else { "PM" });
            found_token = true;
            i += 5;
            continue;
        }
        let c = chars[i];
        // Колко еднакви букви има нататък (за да различим m/mm/mmm/mmmm)
        let mut run = 1;
        while i + run < chars.len() && chars[i + run].eq_ignore_ascii_case(&c) {
            run += 1;
        }
        let consumed = match c.to_ascii_lowercase() {
            'y' => {
                found_token = true;
                if run >= 4 {
                    out.push_str(&format!("{:04}", p.year));
                } else {
                    out.push_str(&format!("{:02}", p.year.rem_euclid(100)));
                }
                run
            }
            'm' => {
                found_token = true;
                // `mm`/`m` след час → минути; иначе месец.
                if seen_hour && run <= 2 {
                    if run == 2 {
                        out.push_str(&format!("{:02}", p.minute));
                    } else {
                        out.push_str(&p.minute.to_string());
                    }
                } else if run >= 4 {
                    out.push_str(month_name_full(p.month));
                } else if run == 3 {
                    out.push_str(month_name_short(p.month));
                } else if run == 2 {
                    out.push_str(&format!("{:02}", p.month));
                } else {
                    out.push_str(&p.month.to_string());
                }
                run
            }
            'd' => {
                found_token = true;
                if run >= 4 {
                    out.push_str(weekday_name_full(weekday_sunday1(serial)));
                } else if run == 3 {
                    out.push_str(weekday_name_short(weekday_sunday1(serial)));
                } else if run == 2 {
                    out.push_str(&format!("{:02}", p.day));
                } else {
                    out.push_str(&p.day.to_string());
                }
                run
            }
            'h' => {
                found_token = true;
                if run >= 2 {
                    out.push_str(&format!("{:02}", hour12));
                } else {
                    out.push_str(&hour12.to_string());
                }
                seen_hour = true;
                run
            }
            'n' => {
                found_token = true;
                if run >= 2 {
                    out.push_str(&format!("{:02}", p.minute));
                } else {
                    out.push_str(&p.minute.to_string());
                }
                run
            }
            's' => {
                found_token = true;
                if run >= 2 {
                    out.push_str(&format!("{:02}", p.second));
                } else {
                    out.push_str(&p.second.to_string());
                }
                run
            }
            _ => {
                out.push(c);
                1
            }
        };
        i += consumed;
    }
    if found_token {
        Some(out)
    } else {
        None
    }
}

// ---------------------------------------------------------------------------
// Парсене на текст → дата (за `DateValue`, `CDate("2024-01-15")`)
// ---------------------------------------------------------------------------

/// Приема `yyyy-mm-dd`, `yyyy-mm-dd hh:mm:ss`, `yyyy-mm-ddThh:mm:ss`,
/// `dd.mm.yyyy`, `dd/mm/yyyy`, `yyyy/mm/dd`, с опционално време —
/// **или само време** (`10:30:00`, `10:30`, `10:30:45 PM`).
///
/// Връща `None`, ако не е разпознато. Резултатът е OLE serial.
///
/// ВАЖНО (`TimeValue`/`CDate("10:30")`): преди тук се изискваше дата и
/// `TimeValue("10:30:00")` гърмеше с "argument #1 is not a date".
/// Сега, ако низът съдържа `:` и НЯМА дата, връщаме само частта от денонощието
/// (0.x), което е точно OLE serial за време без дата.
pub fn parse_date_str(s: &str) -> Option<f64> {
    let s = s.trim();
    if s.is_empty() {
        return None;
    }
    let (date_part, time_part) = if let Some(idx) = s.find(['T', 't']) {
        (&s[..idx], Some(&s[idx + 1..]))
    } else if let Some(idx) = find_space_before_time(s) {
        (&s[..idx], Some(&s[idx + 1..]))
    } else {
        (s, None)
    };

    // Само време: няма дата, но има `:` → `10:30:00` / `10:30 PM`.
    if time_part.is_none() && date_part.contains(':') && parse_date_ymd(date_part).is_none() {
        let (h, mi, se) = parse_hms(date_part)?;
        // Excel: TimeValue("25:00") → Err 13. Без проверката 25:00 ставаше
        // 01:00 тихо — виж `docs/ai/_FIXED.md`.
        if !(0..=23).contains(&h) || !(0..=59).contains(&mi) || !(0..=59).contains(&se) {
            return None;
        }
        return Some((h as f64 * 3600.0 + mi as f64 * 60.0 + se as f64) / 86400.0);
    }

    let (y, m, d) = parse_date_ymd(date_part)?;
    if let Some(tp) = time_part {
        let (h, mi, se) = parse_hms(tp)?;
        Some(datetime_serial(y, m, d, h, mi, se as f64))
    } else {
        Some(date_serial(y, m, d))
    }
}

/// Намира интервала, който разделя дата от време (времето съдържа `:`).
fn find_space_before_time(s: &str) -> Option<usize> {
    let chars: Vec<char> = s.chars().collect();
    for (i, c) in chars.iter().enumerate() {
        if *c == ' ' {
            let rest: String = chars[i + 1..].iter().collect::<String>().trim().to_string();
            let starts_digit = rest.chars().next().map(|c| c.is_ascii_digit()) == Some(true);
            if starts_digit && rest.contains(':') {
                return Some(i);
            }
        }
    }
    None
}

fn parse_date_ymd(s: &str) -> Option<(i64, i64, i64)> {
    let parts: Vec<&str> = s
        .split(['-', '/', '.'])
        .map(|p| p.trim())
        .filter(|p| !p.is_empty())
        .collect();
    if parts.len() != 3 {
        return None;
    }
    let nums: Vec<i64> = parts
        .iter()
        .map(|p| p.parse::<i64>().ok())
        .collect::<Option<Vec<_>>>()?;

    // Първото число е 4-цифрена година → yyyy-mm-dd
    let (y, m, d) = if nums[0] > 31 {
        (nums[0], nums[1], nums[2])
    } else {
        // dd.mm.yyyy / mm/dd/yyyy; евристика по това кой компонент е > 12
        let last_is_year = nums[2] > 31;
        let y = if last_is_year {
            nums[2]
        } else if nums[2] < 50 {
            2000 + nums[2]
        } else {
            1900 + nums[2]
        };
        if nums[0] > 12 {
            (y, nums[1], nums[0])
        } else if nums[1] > 12 {
            (y, nums[0], nums[1])
        } else {
            (y, nums[1], nums[0])
        }
    };
    if m < 1 || m > 12 || d < 1 || d > days_in_month(y, m) {
        return None;
    }
    Some((y, m, d))
}

fn parse_hms(s: &str) -> Option<(i64, i64, i64)> {
    let s = s.trim();
    let upper = s.to_uppercase();
    let pm = upper.contains("PM");
    let am = upper.contains("AM");
    let time_only = s.split_whitespace().next().unwrap_or(s).trim();
    let parts: Vec<&str> = time_only.split(':').collect();
    if parts.len() < 2 {
        return None;
    }
    let mut h: i64 = parts[0].parse().ok()?;
    let m: i64 = parts[1].parse().ok()?;
    let sec: i64 = if parts.len() > 2 {
        parts[2].parse().ok()?
    } else {
        0
    };
    if pm && h < 12 {
        h += 12;
    } else if am && h == 12 {
        h = 0;
    }
    Some((h, m, sec))
}

// ---------------------------------------------------------------------------
// Аритметика върху дати (`DateSerial`, `DateAdd`, `DateDiff`)
// ---------------------------------------------------------------------------

/// `DateSerial(y, m, d)` с навиване: месеците и дните могат да са извън обхват.
/// `DateSerial(2024, 13, 1)` = 2025-01-01; `DateSerial(2024, 1, 0)` = 2023-12-31.
pub fn overflow_serial(year: i64, month: i64, day: i64) -> f64 {
    // Нормализираме месеца в 1..=12
    let y = year + (month - 1).div_euclid(12);
    let m = (month - 1).rem_euclid(12) + 1;
    // Първи ден на месеца + (d-1) дни → навива и дните
    date_serial(y, m, 1) + (day - 1) as f64
}

/// `DateAdd(interval, n, date)`.
///
/// Интервали (VBA): `yyyy`, `q`, `m`, `y`/`d`/`w`, `ww`, `h`, `n`, `s`.
pub fn add_interval(
    interval: &str,
    n: i64,
    p: DateTimeParts,
    time_fraction: f64,
) -> Result<f64, crate::error::VbaError> {
    let date_serial_val = date_serial(p.year, p.month, p.day);
    let new_serial = match interval {
        "yyyy" => {
            let y = p.year + n;
            date_serial(y, p.month, p.day.min(days_in_month(y, p.month)))
        }
        "q" => {
            let months = n * 3;
            add_months(p.year, p.month, p.day, months)
        }
        "m" => add_months(p.year, p.month, p.day, n),
        // `d` (ден), `y` (ден от годината), `w` (делничен ден) — всички + дни
        "d" | "y" | "w" => date_serial_val + n as f64,
        // `ww` — седмици
        "ww" => date_serial_val + (n * 7) as f64,
        // `h` — часове, `n` — минути, `s` — секунди (в дни)
        "h" => date_serial_val + (n as f64) / 24.0,
        "n" => date_serial_val + (n as f64) / 1440.0,
        "s" => date_serial_val + (n as f64) / 86400.0,
        other => {
            return Err(crate::error::VbaError::runtime(format!(
                "Err#5|DateAdd|Invalid procedure call or argument: unknown interval '{}' \
                 (expected yyyy/q/m/d/y/w/ww/h/n/s)",
                other
            )))
        }
    };
    Ok(new_serial + time_fraction)
}

/// Добавя месеци с нормализиране на деня към края на месеца.
fn add_months(year: i64, month: i64, day: i64, months: i64) -> f64 {
    let total = (year * 12 + (month - 1)) + months;
    let y = total.div_euclid(12);
    let m = total.rem_euclid(12) + 1;
    let d = day.min(days_in_month(y, m));
    date_serial(y, m, d)
}

/// `DateDiff(interval, d1, d2 [, firstdayofweek])` — `d2 - d1` в единици `interval`.
pub fn diff_interval(
    interval: &str,
    d1: f64,
    d2: f64,
    first_day: i64,
) -> Result<i64, crate::error::VbaError> {
    let p1 = parts_from_serial(d1);
    let p2 = parts_from_serial(d2);
    let diff = match interval {
        "yyyy" => p2.year - p1.year,
        "q" => (p2.year * 4 + (p2.month - 1) / 3) - (p1.year * 4 + (p1.month - 1) / 3),
        "m" => (p2.year * 12 + (p2.month - 1)) - (p1.year * 12 + (p1.month - 1)),
        "d" | "y" => (d2.floor() - d1.floor()) as i64,
        "w" => ((d2.floor() - d1.floor()) / 7.0) as i64,
        "ww" => week_diff(d1, d2, first_day),
        // Excel: h/n/s ОТРЯЗВАТ към нула, не закръглят. `DateDiff("h", a, b)`
        // за 90 минути е 1, не 2. Преди 1.0.1 се ползваше `.round()`.
        //
        // ⚠️ Нужен е малък епсилон: `d2 - d1` е float, а `0.0625 * 86400`
        // може да даде 5399.999999999999 вместо 5400. Без епсилона точните
        // граници се отрязват с 1 надолу. Епсилонът е относителен
        // (1e-9 от общия брой секунди), не абсолютен.
        "h" => trunc_time(d2 - d1, 24.0),
        "n" => trunc_time(d2 - d1, 1440.0),
        "s" => trunc_time(d2 - d1, 86400.0),
        other => {
            return Err(crate::error::VbaError::runtime(format!(
                "Err#5|DateDiff|Invalid procedure call or argument: unknown interval '{}'",
                other
            )))
        }
    };
    Ok(diff)
}

/// Отрязва `delta` дни към цяло число единици (`per_day` = 24 / 1440 / 86400).
///
/// `.trunc()` сам по себе си чупи точните граници заради float грешка:
/// `DateDiff("s", d, DateAdd("n", 5, d))` дава 5399.999999999999 вместо 5400.
/// Затова добавяме относителен епсилон 1e-9 преди отрязването. Това не влияе
/// на реални разлики (1 наносекунда от 86400 секунди е ~1e-14 дни).
fn trunc_time(delta_days: f64, per_day: f64) -> i64 {
    let units = delta_days * per_day;
    let eps = units.abs() * 1e-9;
    (units + eps.signum() * eps.min(0.5)).trunc() as i64
}

/// Брой граници на седмици между две дати (VBA `DateDiff("ww", ...)`).
fn week_diff(d1: f64, d2: f64, first_day: i64) -> i64 {
    let wd1 = ((weekday_sunday1(d1) - first_day).rem_euclid(7)) as i64;
    let wd2 = ((weekday_sunday1(d2) - first_day).rem_euclid(7)) as i64;
    let days = (d2.floor() - d1.floor()) as i64;
    let sgn = if days >= 0 { 1 } else { -1 };
    let days = days.abs();
    let mut full = days / 7;
    let rem = days % 7;
    // Ако остатъчните дни прескочат началото на нова седмица → +1
    if wd2 < wd1 || (wd2 == wd1 && rem > 0) {
        full += 1;
    }
    sgn * full
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn epoch_is_zero() {
        assert_eq!(date_serial(1899, 12, 30), 0.0);
        assert_eq!(date_serial(1899, 12, 31), 1.0);
        assert_eq!(date_serial(1900, 1, 1), 2.0);
    }

    #[test]
    fn roundtrip_known_dates() {
        // VBA: CDbl(#1/15/2024#) = 45306
        assert_eq!(date_serial(2024, 1, 15), 45306.0);
        let p = parts_from_serial(45306.0);
        assert_eq!(
            (p.year, p.month, p.day, p.hour, p.minute, p.second),
            (2024, 1, 15, 0, 0, 0)
        );
    }

    #[test]
    fn time_fraction_is_part_of_day() {
        let serial = datetime_serial(2024, 1, 15, 12, 0, 0.0);
        assert_eq!(serial, 45306.5);
        let p = parts_from_serial(serial);
        assert_eq!(p.hour, 12);
        assert_eq!(p.minute, 0);
    }

    #[test]
    fn midnight_and_last_second() {
        let near_end = datetime_serial(2024, 1, 15, 23, 59, 59.0);
        let p = parts_from_serial(near_end);
        assert_eq!(p.day, 15);
        assert_eq!((p.hour, p.minute, p.second), (23, 59, 59));
    }

    #[test]
    fn leap_years() {
        assert!(is_leap_year(2024));
        assert!(is_leap_year(2000));
        assert!(!is_leap_year(1900));
        assert!(!is_leap_year(2023));
        assert_eq!(days_in_month(2024, 2), 29);
        assert_eq!(days_in_month(2023, 2), 28);
        let s = date_serial(2024, 2, 29);
        let p = parts_from_serial(s);
        assert_eq!((p.year, p.month, p.day), (2024, 2, 29));
    }

    #[test]
    fn dates_before_epoch_are_negative() {
        let s = date_serial(1899, 12, 29);
        assert_eq!(s, -1.0);
        let p = parts_from_serial(s);
        assert_eq!((p.year, p.month, p.day), (1899, 12, 29));
    }

    #[test]
    fn weekday_matches_vba() {
        // 2024-01-15 е понеделник (VBA vbMonday = 2)
        assert_eq!(weekday_sunday1(date_serial(2024, 1, 15)), 2);
        // 2024-01-14 е неделя
        assert_eq!(weekday_sunday1(date_serial(2024, 1, 14)), 1);
        // 1900-01-01 е понеделник
        assert_eq!(weekday_sunday1(date_serial(1900, 1, 1)), 2);
        // 2024-01-13 е събота
        assert_eq!(weekday_sunday1(date_serial(2024, 1, 13)), 7);
    }

    #[test]
    fn display_date_only_when_midnight() {
        assert_eq!(display_from_serial(date_serial(2024, 1, 15)), "15.01.2024");
        assert_eq!(
            display_from_serial(datetime_serial(2024, 1, 15, 9, 5, 7.0)),
            "15.01.2024 09:05:07"
        );
    }

    #[test]
    fn format_tokens() {
        let s = datetime_serial(2024, 1, 5, 14, 7, 9.0);
        assert_eq!(format_date_serial(s, "yyyy-mm-dd"), "2024-01-05");
        assert_eq!(format_date_serial(s, "dd.mm.yyyy"), "05.01.2024");
        assert_eq!(format_date_serial(s, "dd/mm/yy"), "05/01/24");
        assert_eq!(format_date_serial(s, "hh:nn:ss"), "14:07:09");
        assert_eq!(format_date_serial(s, "h:mm"), "14:07");
        assert_eq!(format_date_serial(s, "h:mm AM/PM"), "2:07 PM");
        assert_eq!(format_date_serial(s, "d mmm yyyy"), "5 Jan 2024");
        assert_eq!(format_date_serial(s, "dddd"), "Friday");
    }

    #[test]
    fn parse_variants() {
        assert_eq!(parse_date_str("2024-01-15"), Some(date_serial(2024, 1, 15)));
        assert_eq!(parse_date_str("15.01.2024"), Some(date_serial(2024, 1, 15)));
        assert_eq!(parse_date_str("15/01/2024"), Some(date_serial(2024, 1, 15)));
        assert_eq!(
            parse_date_str("2024-01-15 10:30:00"),
            Some(datetime_serial(2024, 1, 15, 10, 30, 0.0))
        );
        assert_eq!(
            parse_date_str("2024-01-15T10:30:00"),
            Some(datetime_serial(2024, 1, 15, 10, 30, 0.0))
        );
        assert_eq!(parse_date_str("101 extra words"), None);
        assert_eq!(parse_date_str("2024-13-01"), None);
        assert_eq!(parse_date_str("2023-02-29"), None);
    }
}
