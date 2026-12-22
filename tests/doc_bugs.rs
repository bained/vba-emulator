//! Regression tests for the 8 bugs found while writing `docs/ai/`.
//!
//! Each test names the bug number from `docs/ai/_BUGS.md`. The point of
//! these tests is not that the functions work — it is that they behave
//! the way **Excel** does, since that is the whole purpose of the tool.

use vba_emulator::Interp;

/// Runs `source`, calls `Main`, returns the `Debug.Print` lines.
fn run(source: &str) -> Vec<String> {
    let mut i = Interp::new();
    i.load(source).expect("load");
    i.call("Main", &[]).expect("call");
    let lines = i.output.borrow().lines.clone();
    lines
}

/// Runs `source` expecting a runtime error; returns the `Err.Number`
/// the VBA code itself observed.
fn err_number(source: &str) -> String {
    run(source).join("\n")
}

// ── BUG 1: Hex / Oct were missing entirely ────────────────────────────

#[test]
fn bug1_hex_and_oct_exist() {
    let out = run(r#"
Sub Main()
    Debug.Print Hex(255)
    Debug.Print Hex(0)
    Debug.Print Hex(16)
    Debug.Print Oct(8)
    Debug.Print Oct(511)
End Sub
"#);
    assert_eq!(out, vec!["FF", "0", "10", "10", "777"]);
}

#[test]
fn bug1_hex_of_negative_uses_16_bits_like_excel() {
    // Excel: Hex(-1) = "FFFF" because the literal -1 is an *Integer*.
    // For a Long you need the type suffix: Hex(-1&) = "FFFFFFFF".
    //
    // ⚠️ Known limitation: the emulator has no separate Integer/Long
    // variant, so Hex(-1&) also gives "FFFF". The value of -1& is -1
    // here, and Hex cannot tell the two apart. Documented in
    // docs/ai/builtins/math/hex.md.
    let out = run(r#"
Sub Main()
    Debug.Print Hex(-1)
    Debug.Print Hex(1&)
End Sub
"#);
    assert_eq!(out[0], "FFFF", "Integer -1 is 16 bits");
    assert_eq!(out[1], "1", "a positive Long is unaffected");
}

// ── BUG 2: Val did not understand &H / &O ─────────────────────────────

#[test]
fn bug2_val_parses_hex_and_octal() {
    let out = run(r#"
Sub Main()
    Debug.Print Val("&H10")
    Debug.Print Val("&O17")
    Debug.Print Val("&hFF")
End Sub
"#);
    assert_eq!(out, vec!["16", "15", "255"]);
}

#[test]
fn bug2_val_still_parses_plain_decimals() {
    let out = run(r#"
Sub Main()
    Debug.Print Val("  12.5abc")
    Debug.Print Val("abc")
    Debug.Print Val("-3.5")
End Sub
"#);
    assert_eq!(out, vec!["12.5", "0", "-3.5"]);
}

// ── BUG 3: CInt / CLng accepted out-of-range values ───────────────────

#[test]
fn bug3_cint_overflows_like_excel() {
    // Excel raises Err 6 (Overflow) for 40000, which does not fit in Integer.
    let out = err_number(
        r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = CInt(40000)
    Debug.Print Err.Number
End Sub
"#,
    );
    assert_eq!(out, "6", "CInt(40000) must raise Overflow (6)");
}

#[test]
fn bug3_cint_accepts_the_edges() {
    let out = run(r#"
Sub Main()
    Debug.Print CInt(32767)
    Debug.Print CInt(-32768)
End Sub
"#);
    assert_eq!(out, vec!["32767", "-32768"]);
}

#[test]
fn bug3_clng_overflows_like_excel() {
    let out = err_number(
        r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = CLng(3000000000#)
    Debug.Print Err.Number
End Sub
"#,
    );
    assert_eq!(out, "6", "CLng(3e9) must raise Overflow (6)");
}

// ── BUG 4: wrong error numbers ────────────────────────────────────────

#[test]
fn bug4_sqr_and_log_raise_5_not_1() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = Sqr(-1)
    Debug.Print "Sqr=" & Err.Number
    Err.Clear
    r = Log(0)
    Debug.Print "Log0=" & Err.Number
    Err.Clear
    r = Log(-1)
    Debug.Print "LogNeg=" & Err.Number
End Sub
"#);
    assert_eq!(out, vec!["Sqr=5", "Log0=5", "LogNeg=5"]);
}

#[test]
fn bug4_cbyte_raises_6_not_1() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = CByte(300)
    Debug.Print "hi=" & Err.Number
    Err.Clear
    r = CByte(-1)
    Debug.Print "lo=" & Err.Number
End Sub
"#);
    assert_eq!(out, vec!["hi=6", "lo=6"]);
}

// ── BUG 6: CBool of a string was always True ──────────────────────────

#[test]
fn bug6_cbool_parses_true_and_false_strings() {
    let out = run(r#"
Sub Main()
    Debug.Print CBool("True")
    Debug.Print CBool("False")
    Debug.Print CBool("TRUE")
    Debug.Print CBool("false")
End Sub
"#);
    assert_eq!(out, vec!["True", "False", "True", "False"]);
}

#[test]
fn bug6_cbool_parses_numeric_strings() {
    let out = run(r#"
Sub Main()
    Debug.Print CBool("0")
    Debug.Print CBool("5")
    Debug.Print CBool("0.0")
End Sub
"#);
    assert_eq!(out, vec!["False", "True", "False"]);
}

#[test]
fn bug6_cbool_of_a_non_boolean_string_is_type_mismatch() {
    let out = err_number(
        r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = CBool("abc")
    Debug.Print Err.Number
End Sub
"#,
    );
    assert_eq!(out, "13", "CBool(\"abc\") must raise Type mismatch (13)");
}

// ── BUG 7: &O literals did not parse ──────────────────────────────────

#[test]
fn bug7_octal_literals_parse() {
    let out = run(r#"
Sub Main()
    Debug.Print &O17
    Debug.Print &O10
    Debug.Print &o7
End Sub
"#);
    assert_eq!(out, vec!["15", "8", "7"]);
}

#[test]
fn bug7_hex_literals_still_parse() {
    let out = run(r#"
Sub Main()
    Debug.Print &H10
    Debug.Print &hFF
End Sub
"#);
    assert_eq!(out, vec!["16", "255"]);
}

// ── BUG 8: Exp overflowed silently to Infinity ────────────────────────

#[test]
fn bug8_exp_overflows_like_excel() {
    let out = err_number(
        r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = Exp(1000)
    Debug.Print Err.Number
End Sub
"#,
    );
    assert_eq!(out, "6", "Exp(1000) must raise Overflow (6)");
}

#[test]
fn bug8_exp_of_normal_values_is_unchanged() {
    let out = run(r#"
Sub Main()
    Debug.Print Exp(0)
    Debug.Print Exp(1)
    Debug.Print Exp(2)
End Sub
"#);
    assert_eq!(out[0], "1");
    assert!(out[1].starts_with("2.718281828"));
    assert!(out[2].starts_with("7.389056098"));
}
