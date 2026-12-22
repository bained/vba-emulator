#!/usr/bin/env bash
# ============================================================================
# run-class.sh — пуска .cls клас(ове) + driver .vba в един интерпретатор
# Употреба: run-class.sh examples/04-oop/class_demo.cls examples/04-oop/class_driver.vba Main
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

# Последният аргумент е името на процедурата, предишните са файлове.
entry="${!#}"
files=("${@:1:$#-1}")

cat > examples/dbg_run_class_tmp.rs <<'EOF'
fn main() {
    let args: Vec<String> = std::env::args().skip(1).collect();
    if args.len() < 2 {
        eprintln!("Употреба: <file...> <entry>");
        std::process::exit(2);
    }
    let entry = args.last().unwrap().clone();
    let mut interp = vba_emulator::Interp::new();
    for f in &args[..args.len() - 1] {
        let src = std::fs::read_to_string(f).expect("read file");
        if let Err(e) = interp.load(&src) {
            eprintln!("load {}: {}", f, e);
            std::process::exit(1);
        }
    }
    if let Err(e) = interp.call(&entry, &[]) {
        eprintln!("{}: {}", entry, e);
        std::process::exit(1);
    }
    let lines = interp.output.borrow().lines.clone();
    for l in lines {
        println!("{}", l);
    }
}
EOF
"$CARGO" run --quiet --example dbg_run_class_tmp -- "${files[@]}" "$entry"
rc=$?
rm -f examples/dbg_run_class_tmp.rs
exit $rc
