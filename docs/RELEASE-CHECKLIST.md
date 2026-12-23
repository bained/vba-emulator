# Release checklist — what to update on every version bump

> За AI сесия, която прави релийз. Провери го с
> `scripts/check-release-consistency.sh` — той **хваща** всяко пропуснато
> място. Ако той каже `ALL CONSISTENT`, списъкът е изпълнен.
>
> **Защо съществува този файл.** При релийза на 1.0.3 всичко беше
> обновено освен **две** места с твърдо зададена версия: `docs/ai/index.html`
> (надписът на сайта) и `docs/ai/index.json` (генериран, но от скрипт с
> хардкод `version: "1.0.1"`). Резултатът: **сайтът показваше 1.0.1**, а
> всички други страници бяха актуални. Едно място е достатъчно, за да
> изглежда цялата документация остаряла — а потребителят точно това видя.

---

## 1. Версията — едно място е източникът на истина

| Файл | Как се обновява |
|---|---|
| `Cargo.toml` | **само тук** се пише версията, на ръка |

Всичко останало **трябва да я чете** оттам:

| Файл | Откъде взима версията |
|---|---|
| `docs/ai/index.json` | `scripts/gen-ai-index.js` чете `Cargo.toml` ✅ |
| `docs/ai/index.html` | от `index.json` (placeholder `{{VERSION}}`) ✅ |
| `scripts/mkrelease.sh` | чете `Cargo.toml` ✅ |
| `scripts/check-release-consistency.sh` | чете `Cargo.toml` ✅ |
| `vba-emulator --version` | `env!("CARGO_PKG_VERSION")` ✅ |

⚠️ **Не слагай версията в HTML или JS на ръка.** Ако ти трябва в нов файл —
чети я от `Cargo.toml`/`index.json`, както е направено сега.

## 2. Файлове, които я съдържат като **текст** (обновяват се ръчно)

| Файл | Какво съдържа |
|---|---|
| `README.md` | hero линк `Download vX`, име на ZIP-а, `sha256sum -c`, брой тестове |
| `README_BG.md` | същото на български |
| `AGENTS.md` | `Current version: X` + брой тестове |
| `CLAUDE.md` | `Current version: X` + брой тестове |
| `CHANGELOG.md` | **нова секция** `## [X] — дата` най-отгоре |
| `docs/ai/llms.txt` | заглавие `# vba-emulator X`, брой тестове, брой lint правила |
| `docs/ai/02-cli.md` | `Verified behaviour of vba-emulator X`, `--version` ред |
| `docs/ai/limits.md` | `verified against vba-emulator X` |
| `docs/ai/_FIXED.md` | нова таблица за бъговете от тази версия |
| `docs/ai/05-lint.md` | брой правила (`L1 to L12`) |

## 3. Генерирани файлове — **никога не се редактират на ръка**

| Файл | Регенерира се с |
|---|---|
| `docs/ai/index.json` | `node scripts/gen-ai-index.js` |
| `docs/ai/llms-full.txt` | `scripts/gen-llms-full.sh` |

## 4. Сайтът — проверява се в **истински браузър**

```bash
node scripts/_srv.js docs 8731 &
# после headless Chrome срещу http://127.0.0.1:8731/ai/
```

Какво трябва да се види:
- началната страница показва `vba-emulator <новата версия>`;
- `?p=ai/limits.md` се рендира (не „Could not load“).

⚠️ **`curl` НЕ стига** — страницата е JS-приложение, `curl` вижда празен
`<div>`. Само браузър показва какво вижда потребителят.

⚠️ **След push изчакай GitHub Pages.** `Cache-Control: max-age=600` на
`index.json` — до **10 минути** CDN-ът може да връща старо копие. Ако
провериш веднага след push, виждаш старата версия и си мислиш, че
поправката не е сработила (**точно това се случи при 1.0.3**). За да
различиш „още не е deploy-нато“ от „сгрешен файл“:

```bash
curl -s  https://bained.github.io/vba-emulator/ai/index.json | grep version   # CDN
curl -s  https://raw.githubusercontent.com/<owner>/<repo>/main/docs/ai/index.json | grep version  # repo
curl -sI https://bained.github.io/vba-emulator/ai/index.json | grep -i last-modified
```
Ако двете версии се различават — чакай. Ако съвпадат, но браузърът показва
друго — проблемът е в `index.html`.

## 5. Публикуване

```bash
scripts/mkrelease.sh                 # build + ZIP + SHA256
git tag -a vX -m "..." && git push origin main vX
gh release create vX .tmp/dist/....zip ....sha256 --notes-file ... --target main
```

**Винаги проверявай след качване:**
```bash
gh release download vX --dir .tmp/dl --pattern "*.zip"
sha256sum .tmp/dist/*.zip .tmp/dl/*.zip     # трябва да съвпадат
```
Плюс: бинарят вътре в изтегления ZIP дава ли новата версия (`--version`).

## 6. Накрая

```bash
scripts/check-release-consistency.sh     # трябва: ALL CONSISTENT
```

Ако нещо липсва, скриптът го изброява **с име на файл** — поправи го и
пусни пак, докато не мине.

---

## Бърз списък (копирай в TODO)

```
[ ] Cargo.toml
[ ] CHANGELOG.md (нова секция)
[ ] README.md / README_BG.md (версия, ZIP име, брой тестове)
[ ] AGENTS.md / CLAUDE.md (Current version)
[ ] docs/ai/llms.txt (заглавие, тестове, lint правила)
[ ] docs/ai/02-cli.md
[ ] docs/ai/limits.md
[ ] docs/ai/_FIXED.md (таблица за версията)
[ ] docs/ai/05-lint.md (ако е добавен lint rule)
[ ] node scripts/gen-ai-index.js
[ ] scripts/gen-llms-full.sh
[ ] браузър: начална страница показва новата версия
[ ] tests: целият suite зелен + fmt чист
[ ] scripts/mkrelease.sh
[ ] commit + tag + push
[ ] gh release create + проверка на SHA256 след изтегляне
[ ] scripts/check-release-consistency.sh -> ALL CONSISTENT
```
