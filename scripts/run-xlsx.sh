#!/usr/bin/env bash
# ============================================================================
# run-xlsx.sh — генерира примерен .xlsx и пуска VBA върху него.
# Употреба: run-xlsx.sh [file.vba] [proc]
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

vba="${1:-examples/05-real/tax_from_xlsx.vba}"
proc="${2:-Main}"

cat > examples/dbg_run_xlsx_tmp.rs <<'EOF'
fn main() {
    let args: Vec<String> = std::env::args().skip(1).collect();
    let vba_path = &args[0];
    let proc = &args[1];

    // 1) Генерираме истински .xlsx на диска (за да е видимо за user-а).
    let workbook = r#"<?xml version="1.0"?><workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Покупки" sheetId="1" r:id="rId1"/><sheet name="Report" sheetId="2" r:id="rId2"/></sheets></workbook>"#;
    let rels = r#"<?xml version="1.0"?><Relationships><Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#;
    let shared = r#"<?xml version="1.0"?><sst count="4" uniqueCount="4"><si><t>Акция</t></si><si><t>Брой</t></si><si><t>Цена</t></si><si><t>VWCE</t></si></sst>"#;
    let sheet1 = r#"<?xml version="1.0"?><worksheet><sheetData>
<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c></row>
<row r="2"><c r="A2" t="s"><v>3</v></c><c r="B2"><v>10</v></c><c r="C2"><v>100</v></c></row>
<row r="3"><c r="A3" t="s"><v>3</v></c><c r="B3"><v>5</v></c><c r="C3"><v>100.5</v></c></row>
<row r="4"><c r="A4" t="s"><v>3</v></c><c r="B4"><v>2</v></c><c r="C4"><v>99.5</v></c></row>
</sheetData></worksheet>"#;
    let sheet2 = r#"<?xml version="1.0"?><worksheet><sheetData/></worksheet>"#;

    let bytes = vba_emulator::excel::zip::build_zip(&[
        ("xl/workbook.xml", workbook.as_bytes()),
        ("xl/_rels/workbook.xml.rels", rels.as_bytes()),
        ("xl/sharedStrings.xml", shared.as_bytes()),
        ("xl/worksheets/sheet1.xml", sheet1.as_bytes()),
        ("xl/worksheets/sheet2.xml", sheet2.as_bytes()),
    ]);
    std::fs::write("scripts/_example.xlsx", &bytes).ok();

    // 2) Пускаме VBA върху него.
    let src = std::fs::read_to_string(vba_path).expect("read vba");
    let mut interp = vba_emulator::Interp::new();
    interp.load_workbook(&bytes).expect("load xlsx");
    interp.load(&src).expect("load vba");
    if let Err(e) = interp.call(proc, &[]) {
        eprintln!("{}: {}", proc, e);
        std::process::exit(1);
    }
    let lines = interp.output.borrow().lines.clone();
    for l in lines {
        println!("{}", l);
    }
    // 3) Показваме какво е записано в Report
    let wb = interp.workbook(0).unwrap();
    let rep = wb.sheet("Report").unwrap();
    println!("Report!A1 = {}", rep.get_cell("A1").display());
    println!("Report!B1 = {}", rep.get_cell("B1").display());
}
EOF
"$CARGO" run --quiet --example dbg_run_xlsx_tmp -- "$vba" "$proc"
rc=$?
rm -f examples/dbg_run_xlsx_tmp.rs
exit $rc
