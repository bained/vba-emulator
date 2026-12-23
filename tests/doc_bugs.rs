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
// ── BUG 9-18: string functions (found while writing builtins/strings/) ──

#[test]
fn bug9_replace_honours_start_and_count() {
    let out = run(r#"
Sub Main()
    Debug.Print Replace("aXbXc", "X", "-")
    Debug.Print Replace("aXbXc", "X", "-", 1, 1)
    Debug.Print Replace("aaa", "a", "b", 2)
    Debug.Print Replace("aaa", "a", "b", 3)
    Debug.Print Replace("aXbXc", "X", "-", 2)
End Sub
"#);
    assert_eq!(
        out,
        vec!["a-b-c", "a-bXc", "abb", "aab", "a-b-c"],
        "start is 1-based and count limits the number of replacements"
    );
}

#[test]
fn bug9_replace_text_compare() {
    let out = run(r#"
Sub Main()
    Debug.Print Replace("Hello", "l", "L", 1, -1, vbTextCompare)
    Debug.Print Replace("HeLLo", "l", "x")
    Debug.Print Replace("HeLLo", "l", "x", 1, -1, vbTextCompare)
End Sub
"#);
    assert_eq!(out[0], "HeLLo", "vbTextCompare matches both L and l");
    assert_eq!(
        out[1], "HeLLo",
        "binary compare is case-sensitive: there is no lowercase l in HeLLo"
    );
    assert_eq!(out[2], "Hexxo", "vbTextCompare replaces both L and l");
}

#[test]
fn bug10_instr_three_arg_form_with_compare() {
    // InStr(s, sub, compare) — the first argument is a STRING.
    // This used to fail with "argument #1 is not a number".
    let out = run(r#"
Sub Main()
    Debug.Print InStr("Hello", "L")
    Debug.Print InStr("Hello", "L", vbTextCompare)
    Debug.Print InStr("Hello", "L", vbBinaryCompare)
    Debug.Print InStr(1, "Hello", "L", vbTextCompare)
    Debug.Print InStr(1, "Hello", "L", vbBinaryCompare)
End Sub
"#);
    assert_eq!(out, vec!["0", "3", "0", "3", "0"]);
}

#[test]
fn bug11_split_honours_limit() {
    let out = run(r#"
Sub Main()
    Dim a
    a = Split("a,b,c,d", ",", 2)
    Debug.Print UBound(a) & ": " & Join(a, "|")
    a = Split("a b c")
    Debug.Print UBound(a)
End Sub
"#);
    assert_eq!(
        out[0], "1: a|b,c,d",
        "limit=2 means two elements; the rest stays joined"
    );
    assert_eq!(out[1], "2", "the default delimiter is a space");
}

#[test]
fn bug11_split_empty_string_gives_one_empty_element() {
    let out = run(r#"
Sub Main()
    Dim a
    a = Split("")
    Debug.Print UBound(a) + 1 & " [" & a(0) & "]"
End Sub
"#);
    assert_eq!(
        out[0], "1 []",
        "Split(\"\") is an array with one empty string"
    );
}

#[test]
fn bug11_split_text_compare() {
    let out = run(r#"
Sub Main()
    Dim a
    a = Split("aAXb", "x", -1, vbTextCompare)
    Debug.Print UBound(a) & ": " & Join(a, "|")
End Sub
"#);
    assert_eq!(
        out[0], "1: aA|b",
        "the original text is preserved, only matching ignores case"
    );
}

#[test]
fn bug12_instrrev_honours_start() {
    let out = run(r#"
Sub Main()
    Debug.Print InStrRev("aaa", "a")
    Debug.Print InStrRev("aaa", "a", 2)
    Debug.Print InStrRev("aaa", "a", 1)
    Debug.Print InStrRev("aaa", "a", -1)
End Sub
"#);
    assert_eq!(out, vec!["3", "2", "1", "3"]);
}

#[test]
fn bug13_left_right_reject_negative_length() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = Left("Hello", -1)
    Debug.Print "L=" & Err.Number
    Err.Clear
    r = Right("Hello", -1)
    Debug.Print "R=" & Err.Number
    Err.Clear
    Debug.Print Left("Hello", 0) & "|" & Right("Hello", 0)
End Sub
"#);
    assert_eq!(out, vec!["L=5", "R=5", "|"]);
}

#[test]
fn bug14_mid_rejects_start_below_one() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = Mid("Hello", 0)
    Debug.Print "0=" & Err.Number
    Err.Clear
    r = Mid("Hello", -1)
    Debug.Print "-1=" & Err.Number
    Err.Clear
    r = Mid("Hello", 2, -1)
    Debug.Print "len-1=" & Err.Number
    Err.Clear
    Debug.Print "[" & Mid("Hello", 1) & "][" & Mid("Hello", 2, 0) & "]"
End Sub
"#);
    assert_eq!(out, vec!["0=5", "-1=5", "len-1=5", "[Hello][]"]);
}

#[test]
fn bug15_len_of_null_is_null() {
    let out = run(r#"
Sub Main()
    Debug.Print Len(Empty)
    Debug.Print IsNull(Len(Null))
End Sub
"#);
    assert_eq!(out, vec!["0", "True"]);
}

#[test]
fn bug16_chr_rejects_codes_above_255() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = Chr(300)
    Debug.Print "300=" & Err.Number
    Err.Clear
    r = Chr(-1)
    Debug.Print "-1=" & Err.Number
    Err.Clear
    Debug.Print Len(Chr(0)) & Len(Chr(255))
End Sub
"#);
    assert_eq!(out, vec!["300=5", "-1=5", "11"]);
}

#[test]
fn bug17_asc_of_empty_string_raises_5() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = Asc("")
    Debug.Print Err.Number
    Err.Clear
    Debug.Print Asc("A")
End Sub
"#);
    assert_eq!(out, vec!["5", "65"]);
}

#[test]
fn strings_still_work_for_the_common_cases() {
    let out = run(r#"
Sub Main()
    Debug.Print Len("Hello")
    Debug.Print Left("Hello", 2)
    Debug.Print Right("Hello", 2)
    Debug.Print Mid("Hello", 2, 3)
    Debug.Print Trim("  x  ")
    Debug.Print UCase("aBc")
    Debug.Print LCase("aBc")
    Debug.Print InStr("Hello", "l")
    Debug.Print Replace("aXbXc", "X", "-")
    Debug.Print StrReverse("abc")
    Debug.Print Join(Split("a,b,c", ","), "-")
End Sub
"#);
    assert_eq!(
        out,
        vec!["5", "He", "lo", "ell", "x", "ABC", "abc", "3", "a-b-c", "cba", "a-b-c"]
    );
}

// ── BUG 18-21: lexer / display fixes found in string tests ─────────────

#[test]
fn bug18_scientific_notation_parses() {
    let out = run(r#"
Sub Main()
    Debug.Print 1e2
    Debug.Print 1e10
    Debug.Print 1.5E-3
    Debug.Print 2E5
    Debug.Print TypeName(1e10)
End Sub
"#);
    assert_eq!(out[0], "100");
    assert_eq!(out[1], "10000000000");
    assert_eq!(out[2], "0.0015", "1.5E-3 is 0.0015");
    assert_eq!(out[3], "200000");
    assert_eq!(out[4], "Double", "scientific literals are Double");
}

#[test]
fn bug19_large_double_prints_correctly() {
    // `1e20 as i64` saturates to i64::MAX and printed 9223372036854775807.
    let out = run(r#"
Sub Main()
    Debug.Print 1e20
    Debug.Print 1e19
    Debug.Print CDbl(1e20)
End Sub
"#);
    assert_eq!(out[0], "100000000000000000000");
    assert_eq!(out[1], "10000000000000000000");
    assert_eq!(out[2], "100000000000000000000");
}

#[test]
fn bug20_instr_start_zero_raises_5() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = InStr(0, "Hello", "l")
    Debug.Print Err.Number
End Sub
"#);
    assert_eq!(out, vec!["5"]);
}

#[test]
fn bug21_instrrev_start_zero_raises_5() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = InStrRev("Hello", "l", 0)
    Debug.Print Err.Number
    Err.Clear
    Debug.Print InStrRev("Hello", "l", -1)
End Sub
"#);
    assert_eq!(out, vec!["5", "4"], "-1 still means from the end");
}

#[test]
fn lexer_still_parses_hex_oct_and_int_suffixes_after_the_radix_change() {
    let out = run(r#"
Sub Main()
    Debug.Print &HFF
    Debug.Print &O17
    Debug.Print 5&
    Debug.Print 5#
    Debug.Print 7!
End Sub
"#);
    assert_eq!(out[0], "255", "hex");
    assert_eq!(out[1], "15", "octal");
    assert_eq!(out[2], "5", "Long suffix");
    assert_eq!(out[3], "5", "Double suffix");
    assert_eq!(out[4], "7", "Single suffix");
}

// ── BUG 20-21: Format named formats ───────────────────────────────────

#[test]
fn bug20_format_named_number_formats() {
    let out = run(r#"
Sub Main()
    Debug.Print Format(1234.5, "Standard")
    Debug.Print Format(1234.5, "Fixed")
    Debug.Print Format(1234.5, "Currency")
    Debug.Print Format(0.25, "Percent")
    Debug.Print Format(0, "Standard")
    Debug.Print Format(-1234.5, "Standard")
End Sub
"#);
    assert_eq!(out[0], "1,234.50", "Standard = #,##0.00");
    assert_eq!(out[1], "1234.50", "Fixed = 0.00, no separators");
    assert_eq!(out[2], "$1,234.50", "Currency");
    assert_eq!(out[3], "25.00%", "Percent");
    assert_eq!(out[4], "0.00", "zero still gets 2 decimals");
    assert_eq!(out[5], "-1,234.50", "negative keeps the sign");
}

#[test]
fn bug21_format_named_date_formats() {
    let out = run(r#"
Sub Main()
    Dim d As Date
    d = DateSerial(2024, 3, 15)
    Debug.Print Format(d, "Long Date")
    Debug.Print Format(d, "Short Date")
End Sub
"#);
    assert_eq!(out[0], "Friday, March 15, 2024");
    assert_eq!(out[1], "15/03/2024");
}

#[test]
fn bug21_custom_date_tokens_still_work() {
    // The fix must not break the format strings that DID work.
    let out = run(r#"
Sub Main()
    Dim d As Date
    d = DateSerial(2024, 3, 15)
    Debug.Print Format(d, "yyyy-mm-dd")
    Debug.Print Format(d, "dd.mm.yyyy")
    Debug.Print Format(d, "dddd")
    Debug.Print Format(d, "mmm")
    Debug.Print Format(d, "mmmm")
End Sub
"#);
    assert_eq!(
        out,
        vec!["2024-03-15", "15.03.2024", "Friday", "Mar", "March"]
    );
}
// ── BUG 24-29: date functions ─────────────────────────────────────────

#[test]
fn bug24_dateserial_accepts_time_arguments() {
    // Excel: DateSerial(y, m, d, h, min, s) — 4 to 6 arguments.
    let out = run(r#"
Sub Main()
    Debug.Print CDbl(DateSerial(2024, 1, 1))
    Debug.Print CDbl(DateSerial(2024, 1, 1, 1, 30))
    Debug.Print CDbl(DateSerial(2024, 1, 1, 12, 0, 0))
    Debug.Print Format(DateSerial(2024, 1, 1, 1, 30), "yyyy-mm-dd hh:nn")
End Sub
"#);
    assert_eq!(out[0], "45292", "no time arguments");
    assert_eq!(out[1], "45292.0625", "1h30m is 0.0625 of a day");
    assert_eq!(out[2], "45292.5", "noon is half a day");
    assert_eq!(out[3], "2024-01-01 01:30");
}

#[test]
fn bug25_datediff_hours_truncate_not_round() {
    // Excel: DateDiff("h", a, a+90min) = 1, not 2.
    let out = run(r#"
Sub Main()
    Dim a As Date
    a = DateSerial(2024, 1, 1)
    Debug.Print DateDiff("h", a, a + TimeSerial(1, 30, 0))
    Debug.Print DateDiff("n", a, a + TimeSerial(1, 30, 0))
    Debug.Print DateDiff("s", a, a + TimeSerial(1, 30, 0))
    Debug.Print DateDiff("h", a, a + TimeSerial(2, 0, 0))
End Sub
"#);
    assert_eq!(out[0], "1", "90 minutes is 1 whole hour");
    assert_eq!(out[1], "90");
    assert_eq!(out[2], "5400");
    assert_eq!(out[3], "2", "exactly 2 hours is 2");
}

#[test]
fn bug25_datediff_does_not_lose_exact_boundaries() {
    // Float error: 0.0625 * 86400 can be 5399.999999999999, truncating to 5399.
    let out = run(r#"
Sub Main()
    Dim d As Date
    d = DateSerial(2024, 1, 1)
    Debug.Print DateDiff("s", d, DateAdd("n", 5, d))
    Debug.Print DateDiff("n", d, DateAdd("h", 2, d))
    Debug.Print DateDiff("h", d, DateAdd("d", 7, d))
End Sub
"#);
    assert_eq!(out, vec!["300", "120", "168"]);
}

#[test]
fn bug26_monthname_and_weekdayname_raise_5_out_of_range() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = MonthName(0)
    Debug.Print "M0=" & Err.Number
    Err.Clear
    r = MonthName(13)
    Debug.Print "M13=" & Err.Number
    Err.Clear
    r = WeekdayName(0)
    Debug.Print "W0=" & Err.Number
    Err.Clear
    r = WeekdayName(8)
    Debug.Print "W8=" & Err.Number
    Err.Clear
    Debug.Print MonthName(1) & "/" & WeekdayName(1)
End Sub
"#);
    assert_eq!(out, vec!["M0=5", "M13=5", "W0=5", "W8=5", "January/Sunday"]);
}

#[test]
fn bug27_date_errors_are_13_not_1() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = DateValue("not a date")
    Debug.Print "DV=" & Err.Number
    Err.Clear
    r = CDate("not a date")
    Debug.Print "CD=" & Err.Number
    Err.Clear
    r = TimeValue("not a time")
    Debug.Print "TV=" & Err.Number
End Sub
"#);
    assert_eq!(out, vec!["DV=13", "CD=13", "TV=13"]);
}

#[test]
fn bug28_timevalue_rejects_out_of_range_time() {
    // Excel: TimeValue("25:00") is Err 13, not 01:00.
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = TimeValue("25:00")
    Debug.Print "25=" & Err.Number
    Err.Clear
    r = TimeValue("10:75")
    Debug.Print "75=" & Err.Number
    Err.Clear
    Debug.Print CDbl(TimeValue("23:59:59")) < 1
End Sub
"#);
    assert_eq!(out, vec!["25=13", "75=13", "True"]);
}

#[test]
fn bug29_bad_interval_raises_5() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = DateAdd("x", 1, DateSerial(2024, 1, 1))
    Debug.Print "Add=" & Err.Number
    Err.Clear
    r = DateDiff("x", DateSerial(2024, 1, 1), DateSerial(2024, 1, 2))
    Debug.Print "Diff=" & Err.Number
End Sub
"#);
    assert_eq!(out, vec!["Add=5", "Diff=5"]);
}

#[test]
fn date_functions_still_work_on_the_happy_path() {
    let out = run(r#"
Sub Main()
    Dim d As Date
    d = DateSerial(2024, 3, 15)
    Debug.Print Year(d) & "-" & Month(d) & "-" & Day(d)
    Debug.Print Weekday(d)
    Debug.Print Weekday(d, vbMonday)
    Debug.Print DateDiff("d", DateSerial(2024, 1, 1), DateSerial(2024, 3, 1))
    Debug.Print DateDiff("m", DateSerial(2024, 1, 15), DateSerial(2024, 4, 14))
    Debug.Print Format(DateAdd("m", 1, DateSerial(2024, 1, 31)), "yyyy-mm-dd")
    Debug.Print Format(DateAdd("d", 10, d), "yyyy-mm-dd")
    Debug.Print MonthName(3) & "/" & WeekdayName(6)
End Sub
"#);
    assert_eq!(
        out,
        vec![
            "2024-3-15",
            "6",
            "5",
            "60",
            "3",
            "2024-02-29",
            "2024-03-25",
            "March/Friday"
        ]
    );
}
// ── BUG 31-34: type checks ────────────────────────────────────────────

#[test]
fn bug31_isobject_of_nothing_is_true() {
    // Microsoft: "IsObject returns True even if the variable has been set
    // to Nothing."
    let out = run(r#"
Sub Main()
    Dim o As Object
    Debug.Print IsObject(Nothing)
    Debug.Print IsObject(o)
    Debug.Print IsObject(Empty)
    Debug.Print IsObject(Null)
    Debug.Print IsObject(5)
End Sub
"#);
    assert_eq!(out, vec!["True", "True", "False", "False", "False"]);
}

#[test]
fn bug32_bounds_of_a_non_array_raise_13() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = UBound(5)
    Debug.Print "U=" & Err.Number
    Err.Clear
    r = LBound("x")
    Debug.Print "L=" & Err.Number
End Sub
"#);
    assert_eq!(out, vec!["U=13", "L=13"]);
}

#[test]
fn bug33_concat_treats_null_as_empty_string() {
    // Excel: "a" & Null is "a", not "aNull" and not Null.
    let out = run(r#"
Sub Main()
    Debug.Print "[" & ("a" & Null) & "]"
    Debug.Print "[" & (Null & "b") & "]"
    Debug.Print "[" & (Null & Null) & "]"
    Debug.Print IsNull(Null + 1)
End Sub
"#);
    assert_eq!(out[0], "[a]", "& skips Null on the right");
    assert_eq!(out[1], "[b]", "& skips Null on the left");
    assert_eq!(out[2], "[]", "Null & Null is an empty string");
    assert_eq!(out[3], "True", "but + still propagates Null");
}

#[test]
fn iif_evaluates_both_branches_like_excel() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim r
    r = IIf(True, 1, 1 / 0)
    Debug.Print "err=" & Err.Number
    Err.Clear
    r = IIf(True, "a", "b")
    Debug.Print r
End Sub
"#);
    assert_eq!(
        out,
        vec!["err=11", "a"],
        "the unused branch is still evaluated"
    );
}

#[test]
fn type_checks_still_work_on_the_happy_path() {
    let out = run(r#"
Sub Main()
    Dim v, n As Long, a(3) As Long
    Debug.Print IsEmpty(v)
    Debug.Print IsNull(Null)
    Debug.Print IsNumeric("5")
    Debug.Print IsNumeric("abc")
    Debug.Print IsDate("2024-03-15")
    Debug.Print IsArray(a)
    Debug.Print IsArray(n)
    Debug.Print TypeName(n)
    Debug.Print TypeName(Empty)
    Debug.Print VarType(n)
    Debug.Print VarType(Empty)
End Sub
"#);
    assert_eq!(
        out,
        vec!["True", "True", "True", "False", "True", "True", "False", "Long", "Empty", "3", "0"]
    );
}
// ── BUG 35: array bounds ──────────────────────────────────────────────

#[test]
fn bug35_missing_dimension_raises_9() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim a, r
    a = Array(1, 2, 3)
    r = LBound(a, 2)
    Debug.Print "LB=" & Err.Number
    Err.Clear
    Dim m(1 To 2, 1 To 3) As Long
    r = UBound(m, 3)
    Debug.Print "UB=" & Err.Number
    Err.Clear
    r = LBound(m, 0)
    Debug.Print "zero=" & Err.Number
End Sub
"#);
    assert_eq!(
        out,
        vec!["LB=9", "UB=9", "zero=9"],
        "a missing dimension is Subscript out of range (9)"
    );
}

#[test]
fn arrays_bounds_and_bases_are_correct() {
    let out = run(r#"
Sub Main()
    Dim a
    a = Array(1, 2, 3)
    Debug.Print LBound(a) & ".." & UBound(a)

    Dim d(3) As Long
    Debug.Print LBound(d) & ".." & UBound(d)

    Dim m(1 To 2, 5 To 9) As Long
    Debug.Print LBound(m) & ".." & UBound(m)
    Debug.Print LBound(m, 2) & ".." & UBound(m, 2)

    Dim e
    e = Array()
    Debug.Print UBound(e)
End Sub
"#);
    assert_eq!(
        out,
        vec![
            "0..2", // Array(1,2,3) is 0-based, 3 elements
            "0..3", // Dim d(3) is FOUR elements
            "1..2", // first dimension
            "5..9", // second dimension
            "-1"    // empty array
        ]
    );
}

#[test]
fn array_elements_keep_their_types() {
    let out = run(r#"
Sub Main()
    Dim a
    a = Array(1, "two", 3.5, True, Null)
    Debug.Print TypeName(a(0))
    Debug.Print TypeName(a(1))
    Debug.Print TypeName(a(2))
    Debug.Print IsNull(a(4))
End Sub
"#);
    assert_eq!(out, vec!["Long", "String", "Double", "True"]);
}

#[test]
fn array_loop_idioms_work() {
    let out = run(r#"
Sub Main()
    Dim a() As Variant, i As Long
    ReDim a(0 To 2)
    a(0) = 1 : a(1) = 2 : a(2) = 3

    ' grow with preserve
    ReDim Preserve a(LBound(a) To UBound(a) + 1)
    a(UBound(a)) = 99
    Debug.Print Join(a, ",")

    ' count
    Debug.Print UBound(a) - LBound(a) + 1

    ' safe loop over an empty array does not run
    Dim e, hits As Long
    e = Array()
    For i = LBound(e) To UBound(e)
        hits = hits + 1
    Next i
    Debug.Print hits
End Sub
"#);
    assert_eq!(out, vec!["1,2,3,99", "4", "0"]);
}

// ══════════════════════════════════════════════════════════════════════
// Files group — docs/ai/builtins/files/
//
// Every test below writes into its own directory under %TEMP%, so they do
// not disturb each other or the user's files.
// ══════════════════════════════════════════════════════════════════════

/// A fresh, empty directory under %TEMP% for one test.
fn files_dir(tag: &str) -> std::path::PathBuf {
    let p = std::env::temp_dir().join(format!("vba_doc_{}_{}", tag, std::process::id()));
    let _ = std::fs::remove_dir_all(&p);
    std::fs::create_dir_all(&p).expect("create temp dir");
    p
}

/// Runs `source` with the file table rooted at `dir`.
fn run_in(dir: &std::path::Path, source: &str) -> Vec<String> {
    let mut i = Interp::with_sandbox(dir);
    i.load(source).expect("load");
    i.call("Main", &[]).expect("call");
    let lines = i.output.borrow().lines.clone();
    lines
}

// ── BUG 36: GetAttr returned 0 for every file ────────────────────────

/// Microsoft's GetAttr page: "vbArchive 32 — File has changed since last
/// backup", and the worked example says `GetAttr("MYDIR")` returns `16`.
/// Windows marks every new file with Archive, so `GetAttr(file)` is `32`.
///
/// Before the fix the emulator returned `0` for a file (only `16` for a
/// directory). A macro written as `If GetAttr(f) And vbArchive Then` was
/// silently always false.
#[test]
fn bug36_getattr_returns_archive_for_a_file() {
    let dir = files_dir("attr_file");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    Dim f As Integer
    f = FreeFile
    Open "a.txt" For Output As #f
    Print #f, "x"
    Close #f
    Debug.Print GetAttr("a.txt")
    Debug.Print GetAttr("a.txt") And vbArchive
    Debug.Print GetAttr("a.txt") And vbDirectory
End Sub
"#,
    );
    assert_eq!(
        out,
        vec!["32", "32", "0"],
        "a plain file must report vbArchive (32), not 0 and not vbDirectory"
    );
}

/// Microsoft's doc says a directory is `16`. It must NOT also carry
/// Archive (that would be 48).
#[test]
fn bug36_getattr_returns_16_for_a_directory() {
    let dir = files_dir("attr_dir");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    MkDir "sub"
    Debug.Print GetAttr("sub")
    Debug.Print (GetAttr("sub") And vbDirectory) <> 0
    Debug.Print (GetAttr("sub") And vbArchive) <> 0
End Sub
"#,
    );
    assert_eq!(out, vec!["16", "True", "False"]);
}

/// The idiom from every VBA book: `(GetAttr(p) And vbDirectory) <> 0`.
/// Before the fix a directory gave 16 and a file gave 0 — the idiom
/// worked, but `And vbArchive` did not. Both must work now.
#[test]
fn bug36_getattr_directory_test_is_usable() {
    let dir = files_dir("attr_idiom");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    MkDir "folder"
    Open "file.txt" For Output As #1
    Print #1, "x"
    Close #1
    Debug.Print "folder is dir: " & ((GetAttr("folder") And vbDirectory) <> 0)
    Debug.Print "file is dir: " & ((GetAttr("file.txt") And vbDirectory) <> 0)
End Sub
"#,
    );
    assert_eq!(
        out,
        vec!["folder is dir: True", "file is dir: False"],
        "GetAttr + And vbDirectory must separate a folder from a file"
    );
}

/// A file that does not exist raises Err 53, exactly like Excel
/// ("File not found").
#[test]
fn bug36_getattr_missing_file_is_err_53() {
    let dir = files_dir("attr_missing");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    On Error Resume Next
    Dim a As Long
    a = GetAttr("nope.txt")
    Debug.Print Err.Number
End Sub
"#,
    );
    assert_eq!(out, vec!["53"]);
}

// ── BUG 37: Dir was a stub — no wildcards, no iteration ──────────────

/// `Dir("*.txt")` must return every matching name and then `""`.
/// Before the fix `Dir` only echoed back the literal path if it existed,
/// so `Dir("*.txt")` returned `""` and any `Do While Dir <> ""` loop was
/// dead code.
#[test]
fn bug37_dir_wildcard_lists_and_terminates() {
    let dir = files_dir("dir_wild");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    Dim i As Integer
    For i = 1 To 3
        Open "f" & i & ".txt" For Output As #1
        Print #1, "x"
        Close #1
    Next i
    Open "skip.log" For Output As #1
    Print #1, "x"
    Close #1

    Dim n As Long, name As String
    name = Dir("*.txt")
    Do While name <> ""
        n = n + 1
        name = Dir
    Loop
    Debug.Print "count=" & n
    Debug.Print "done=[" & Dir & "]"
End Sub
"#,
    );
    assert_eq!(
        out,
        vec!["count=3", "done=[]"],
        "three .txt files, and the loop terminates with an empty string"
    );
}

/// Excel returns names in case-insensitive order. `fs::read_dir` returns
/// them in whatever order the filesystem likes, so the emulator sorts.
#[test]
fn bug37_dir_returns_sorted_names() {
    let dir = files_dir("dir_sorted");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    Open "c.txt" For Output As #1
    Print #1, "x"
    Close #1
    Open "a.txt" For Output As #1
    Print #1, "x"
    Close #1
    Open "B.txt" For Output As #1
    Print #1, "x"
    Close #1

    Dim names As String, f As String
    f = Dir("*.txt")
    Do While f <> ""
        names = names & f & ","
        f = Dir
    Loop
    Debug.Print names
End Sub
"#,
    );
    assert_eq!(
        out,
        vec!["a.txt,B.txt,c.txt,"],
        "case-insensitive alphabetical order, as Dir does on Windows"
    );
}

/// `Dir` returns the NAME, not the path (measured in Excel: `Dir(p)`
/// gave `vba_flen.txt`, not the full path).
#[test]
fn bug37_dir_returns_the_name_not_the_path() {
    let dir = files_dir("dir_name");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    Open "report.txt" For Output As #1
    Print #1, "x"
    Close #1
    Debug.Print Dir("report.txt")
    MkDir "sub"
    Debug.Print "sub=[" & Dir("sub\*.txt") & "]"
End Sub
"#,
    );
    assert_eq!(
        out,
        vec!["report.txt", "sub=[]"],
        "name only, and sub/ is empty"
    );
}

/// A directory must be given explicitly: `Dir("sub\*.txt")` reads inside
/// `sub`, while `Dir("*.txt")` reads the current folder.
#[test]
fn bug37_dir_pattern_may_include_a_directory() {
    let dir = files_dir("dir_sub");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    Open "top.txt" For Output As #1
    Print #1, "x"
    Close #1
    MkDir "sub"
    Open "sub\inner.txt" For Output As #1
    Print #1, "x"
    Close #1

    Debug.Print "top=[" & Dir("*.txt") & "]"
    Debug.Print "top next=[" & Dir & "]"
    Debug.Print "sub=[" & Dir("sub\*.txt") & "]"
End Sub
"#,
    );
    assert_eq!(
        out,
        vec!["top=[top.txt]", "top next=[]", "sub=[inner.txt]"],
        "the directory part of the pattern selects the folder"
    );
}

/// `?` matches exactly one character; `*` matches any run. The extension
/// is case-insensitive (`Dir("*.dat")` finds `Mixed.Dat`).
#[test]
fn bug37_dir_question_mark_and_case_insensitive_extension() {
    let dir = files_dir("dir_qmark");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    Open "ab1.txt" For Output As #1
    Print #1, "x"
    Close #1
    Open "ab12.txt" For Output As #1
    Print #1, "x"
    Close #1
    Open "Mixed.Dat" For Output As #1
    Print #1, "x"
    Close #1

    Debug.Print "one_char=[" & Dir("ab?.txt") & "]"
    Debug.Print "one_char_next=[" & Dir & "]"
    Debug.Print "upper=[" & Dir("*.dat") & "]"
End Sub
"#,
    );
    assert_eq!(
        out,
        vec![
            "one_char=[ab1.txt]",
            "one_char_next=[]",
            "upper=[Mixed.Dat]"
        ],
        "? is exactly one character; the extension match ignores case"
    );
}

/// Regression guard: `Dir` on an empty directory must return `""` without
/// panicking. The first version of the implementation panicked with
/// `removal index (is 0) should be < len` because `remove(0)` ran before
/// the emptiness check.
#[test]
fn bug37_dir_on_an_empty_directory_is_empty_string() {
    let dir = files_dir("dir_empty");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    Debug.Print "first=[" & Dir("*.txt") & "]"
    Debug.Print "again=[" & Dir & "]"
    Debug.Print "and again=[" & Dir & "]"
End Sub
"#,
    );
    assert_eq!(out, vec!["first=[]", "again=[]", "and again=[]"]);
}

// ── BUG 38: SetAttr was a silent no-op ───────────────────────────────

/// `SetAttr f, vbReadOnly` used to return `Empty` and change nothing,
/// so `GetAttr(f)` stayed 32 while Excel reports 33 (`vbArchive Or
/// vbReadOnly`).
///
/// Known limitation: only `vbReadOnly` is implemented — `vbHidden` and
/// `vbSystem` need platform calls that `std::fs` does not offer.
#[test]
fn bug38_setattr_readonly_is_visible_to_getattr() {
    let dir = files_dir("setattr_ro");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    Open "ro.txt" For Output As #1
    Print #1, "x"
    Close #1
    Debug.Print "before=" & GetAttr("ro.txt")
    SetAttr "ro.txt", vbReadOnly
    Debug.Print "after=" & GetAttr("ro.txt")
    Debug.Print "and=" & ((GetAttr("ro.txt") And vbReadOnly) <> 0)
    SetAttr "ro.txt", vbNormal
    Debug.Print "back=" & GetAttr("ro.txt")
End Sub
"#,
    );
    assert_eq!(out[0], "before=32", "a plain file starts at vbArchive");
    assert_eq!(
        out[1], "after=33",
        "vbArchive Or vbReadOnly = 33, as Excel reports"
    );
    assert_eq!(out[2], "and=True", "the ReadOnly bit is really set");
    assert_eq!(out[3], "back=32", "vbNormal clears the ReadOnly bit");
}

// ── BUG 39: Loc reported the raw byte offset in sequential mode ──────

/// Microsoft's Loc page: for sequential files the return value is
/// "current byte position in the file divided by 128". The emulator
/// returned the raw byte position (8 after reading a 7-byte line) instead
/// of 0. For the common case — a short text file — Excel always gives 0.
#[test]
fn bug39_loc_in_sequential_mode_is_position_divided_by_128() {
    let dir = files_dir("loc_seq");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    Open "s.txt" For Output As #1
    Print #1, "12345"
    Close #1

    Open "s.txt" For Input As #1
    Debug.Print "before=" & Loc(1)
    Dim s As String
    Line Input #1, s
    Debug.Print "after=" & Loc(1)
    Debug.Print "len=" & Len(s)
    Close #1
End Sub
"#,
    );
    assert_eq!(
        out,
        vec!["before=0", "after=0", "len=5"],
        "7 bytes is less than one 128-byte block, so Loc is 0, not 8"
    );
}

/// Binary mode: `Loc` is the **1-based position of the next byte**, in the
/// same coordinate system as `Seek #n, pos` (documented under the `Seek`
/// statement). See `FileTable::loc` for why this reading was chosen.
#[test]
fn bug39_loc_in_binary_mode_is_the_next_byte_position() {
    let dir = files_dir("loc_bin");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    Open "b.dat" For Output As #1
    Print #1, "12345"
    Close #1

    Open "b.dat" For Binary As #1
    Debug.Print "start=" & Loc(1)
    Dim a As Byte, b As Byte
    Get #1, , a
    Debug.Print "one=" & Loc(1)
    Get #1, , b
    Debug.Print "two=" & Loc(1)
    Debug.Print "lof=" & LOF(1)
    Close #1
End Sub
"#,
    );
    assert_eq!(
        out,
        vec!["start=1", "one=2", "two=3", "lof=7"],
        "Loc is 1-based and moves past the bytes read, like Seek #n, pos"
    );
}

// ── BUG 40: FileLen while the file was open ─────────────────────────

/// Microsoft's FileLen page: "If the specified file is open when the
/// FileLen function is called, the value returned represents the size of
/// the file **immediately before it was opened**."
///
/// This is the "FileLen mystery" from `HANDOVER.md` §3: the first probe
/// reported 0 because it called FileLen while the file was open for
/// Output. It was never an emulator bug — but the emulator also returned
/// 0 there (Output truncates the file on disk at once), so it happened to
/// match. This test pins down the documented behaviour.
#[test]
fn bug40_filelen_while_open_reports_the_size_before_opening() {
    let dir = files_dir("filelen_open");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    Open "data.txt" For Output As #1
    Print #1, "12345"
    Close #1
    Debug.Print "closed=" & FileLen("data.txt")

    ' Reopening for Output truncates the file on disk at once.
    Open "data.txt" For Output As #1
    Print #1, "AB"
    Debug.Print "open=" & FileLen("data.txt")
    Debug.Print "lof=" & LOF(1)
    Close #1
    Debug.Print "after=" & FileLen("data.txt")
End Sub
"#,
    );
    assert_eq!(
        out,
        vec![
            "closed=7", // "12345" + CRLF
            "open=7",   // size BEFORE opening — NOT 0 and not 4
            "lof=4",    // LOF is the live size
            "after=4",  // "AB" + CRLF
        ],
        "for an open file FileLen reports the size before opening; LOF is the live size"
    );
}

// ── BUG 41: LOF / EOF edge cases ────────────────────────────────────

/// `LOF` is the file size in bytes, from inside the handle — it does not
/// change with reads. `FileLen` of a closed file and `LOF` of the open
/// file agree right after opening.
#[test]
fn bug41_lof_is_the_size_and_does_not_move() {
    let dir = files_dir("lof_size");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    Open "z.txt" For Output As #1
    Print #1, "abcdef"
    Close #1

    Open "z.txt" For Input As #1
    Debug.Print "lof=" & LOF(1)
    Dim s As String
    Line Input #1, s
    Debug.Print "lof_after=" & LOF(1)
    Debug.Print "len=" & Len(s)
    Debug.Print "filelen=" & FileLen("z.txt")
    Close #1
End Sub
"#,
    );
    assert_eq!(
        out,
        vec!["lof=8", "lof_after=8", "len=6", "filelen=8"],
        "6 characters + CRLF = 8 bytes, and LOF does not move with reads"
    );
}

/// `EOF` is `True` for an empty file and for a file opened for Output.
#[test]
fn bug41_eof_of_an_empty_and_an_output_file_is_true() {
    let dir = files_dir("eof_empty");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    Open "empty.txt" For Output As #1
    Close #1
    Open "empty.txt" For Input As #1
    Debug.Print "empty=" & EOF(1)
    Close #1

    Open "written.txt" For Output As #1
    Print #1, "x"
    Debug.Print "output=" & EOF(1)
    Close #1
End Sub
"#,
    );
    assert_eq!(
        out,
        vec!["empty=True", "output=True"],
        "an empty file has reached EOF; an Output file has nothing to read"
    );
}

/// `LOF` and `EOF` on a number that was never opened raise Err 52.
#[test]
fn bug41_lof_and_eof_on_an_unopened_number_are_err_52() {
    let dir = files_dir("lof_err");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    On Error Resume Next
    Dim x As Long, b As Boolean
    x = LOF(99)
    Debug.Print "lof=" & Err.Number
    Err.Clear
    b = EOF(99)
    Debug.Print "eof=" & Err.Number
End Sub
"#,
    );
    assert_eq!(out, vec!["lof=52", "eof=52"]);
}

/// `Loc` on a file number that is not open raises Err 52.
#[test]
fn bug39_loc_on_an_unopened_number_is_err_52() {
    let dir = files_dir("loc_err");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    On Error Resume Next
    Dim x As Long
    x = Loc(99)
    Debug.Print Err.Number
End Sub
"#,
    );
    assert_eq!(out, vec!["52"]);
}

// ── BUG 42: FreeFile does not reuse a number that is open ────────────

/// Microsoft: "Use FreeFile to supply a file number that is not already
/// in use." The default range is 1–255.
#[test]
fn bug42_freefile_skips_open_numbers() {
    let dir = files_dir("freefile");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    Dim a As Integer, b As Integer, c As Integer
    a = FreeFile
    Debug.Print "a=" & a
    Open "one.txt" For Output As #a
    b = FreeFile
    Debug.Print "b=" & b
    Open "two.txt" For Output As #b
    c = FreeFile
    Debug.Print "c=" & c
    Close #a
    Debug.Print "after_close=" & FreeFile
    Close
End Sub
"#,
    );
    assert_eq!(
        out,
        vec!["a=1", "b=2", "c=3", "after_close=1"],
        "the first free number, never a number that is already open"
    );
}

// ── BUG 43: FileDateTime is a date, not a string ─────────────────────

/// Microsoft: FileDateTime returns a Variant (Date). The value is the OLE
/// serial, so `IsDate` is True and numerical comparisons work. The exact
/// value depends on when the file was written, so the test pins the type
/// and a sane lower bound (year 2000 starts at serial 36526).
#[test]
fn bug43_filedatetime_is_a_real_date() {
    let dir = files_dir("fdt");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    Open "t.txt" For Output As #1
    Print #1, "x"
    Close #1
    Dim d
    d = FileDateTime("t.txt")
    Debug.Print "isdate=" & IsDate(d)
    Debug.Print "typename=" & TypeName(d)
    Debug.Print "after_2000=" & (d > 36526)
    Debug.Print "year_ok=" & (Year(d) >= 2024)
End Sub
"#,
    );
    assert_eq!(
        out,
        vec![
            "isdate=True",
            "typename=Date",
            "after_2000=True",
            "year_ok=True"
        ],
        "FileDateTime returns a Date usable with Year / DateDiff"
    );
}

/// A missing file raises Err 53 (File not found), not a silent zero.
#[test]
fn bug43_filedatetime_missing_file_is_err_53() {
    let dir = files_dir("fdt_missing");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    On Error Resume Next
    Dim d
    d = FileDateTime("nope.txt")
    Debug.Print Err.Number
End Sub
"#,
    );
    assert_eq!(out, vec!["53"]);
}

// ── BUG 44: what is NOT there (so the docs do not promise it) ───────

/// **Seek is a STATEMENT, not a function.** This is the one place the
/// files group goes wrong when you assume symmetry with `Loc`: there is
/// no `x = Seek(n)`. Writing it that way is a **parse error in Excel
/// too** (a keyword cannot start an expression), so the emulator is
/// right to reject it. `Seek #n, pos` works.
///
/// Pinned here so `files/_all.md` documents 8 functions, not 9.
#[test]
fn bug44_seek_is_a_statement_not_a_function() {
    let dir = files_dir("seek_stmt");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    Open "s.dat" For Output As #1
    Print #1, "12345"
    Close #1

    Open "s.dat" For Binary As #1
    Seek #1, 3
    Debug.Print "loc_after_seek=" & Loc(1)
    Dim b As Byte
    Get #1, , b
    Debug.Print "loc_after_get=" & Loc(1)
    Close #1
End Sub
"#,
    );
    assert_eq!(
        out,
        vec!["loc_after_seek=3", "loc_after_get=4"],
        "Seek #n, pos is 1-based and Loc is in the same coordinate system"
    );
}

/// `x = Seek(n)` must fail to parse — exactly like Excel, where `Seek` is
/// a statement keyword. Guards against someone "helpfully" adding it.
#[test]
fn bug44_seek_as_a_value_is_a_parse_error() {
    let mut i = Interp::new();
    let err = i
        .load("Sub Main()\n    Dim x As Long\n    x = Seek(1)\nEnd Sub\n")
        .expect_err("`x = Seek(1)` must not parse");
    let msg = format!("{}", err);
    assert!(
        msg.contains("unexpected token") && msg.contains("Seek"),
        "expected a parse error mentioning Seek, got: {}",
        msg
    );
}

/// Every documented file function must be callable and must NOT raise
/// Err 35 (unknown procedure). Narrowed copy of
/// `every_stateful_builtin_is_implemented` for the files group.
#[test]
fn bug44_every_documented_file_function_has_a_builtin() {
    let dir = files_dir("files_all");
    let out = run_in(
        &dir,
        r#"
Sub Main()
    Open "a.txt" For Output As #1
    Print #1, "x"
    Close #1

    On Error Resume Next
    Dim x As Long, b As Boolean, s As String, d

    Err.Clear : x = FreeFile              : Debug.Print "FreeFile=" & Err.Number
    Err.Clear : x = FileLen("a.txt")      : Debug.Print "FileLen=" & Err.Number
    Err.Clear : x = GetAttr("a.txt")      : Debug.Print "GetAttr=" & Err.Number
    Err.Clear : d = FileDateTime("a.txt") : Debug.Print "FileDateTime=" & Err.Number
    Err.Clear : s = Dir("*.txt")          : Debug.Print "Dir=" & Err.Number

    Open "a.txt" For Input As #2
    Err.Clear : b = EOF(2) : Debug.Print "EOF=" & Err.Number
    Err.Clear : x = LOF(2) : Debug.Print "LOF=" & Err.Number
    Err.Clear : x = Loc(2) : Debug.Print "Loc=" & Err.Number
    Close #2
End Sub
"#,
    );
    assert_eq!(
        out,
        vec![
            "FreeFile=0",
            "FileLen=0",
            "GetAttr=0",
            "FileDateTime=0",
            "Dir=0",
            "EOF=0",
            "LOF=0",
            "Loc=0",
        ],
        "all 8 documented file functions exist and run without Err 35"
    );
}

// ══════════════════════════════════════════════════════════════════════
// Parser bugs found while chasing the files-group examples
// ══════════════════════════════════════════════════════════════════════

/// **BUG 45:** `a = 1: b = 2` — verified, already worked.
///
/// Kept as a regression guard while labels are being constrained. It did
/// **not** parse wrong on the committed binary `80ed553`; only `:` after
/// a *call* broke (see `bug46_`). The `Hello: Hello` case is the one
/// where `Ident ':'` being an unconditional label really hurt — the
/// second call was swallowed (see `bug45_two_calls_on_one_line_both_run`).
#[test]
fn bug45_colon_chains_two_assignments() {
    let out = run(r#"
Sub Main()
    Dim a As Long, b As Long
    a = 1: b = 2
    Debug.Print a + b
End Sub
"#);
    assert_eq!(out, vec!["3"]);
}

/// **BUG 45b:** `Hello: Hello` silently ran the sub **once**.
///
/// `Ident ':'` was *always* a **label**, so the second `Hello` was
/// swallowed as one more argument of the first. Measured on `80ed553`:
/// prints `hi` once. A label is now recognised only when its name is the
/// target of a `GoTo` in the same module.
#[test]
fn bug45_two_calls_on_one_line_both_run() {
    let out = run(r#"
Sub Main()
    Hello: Hello
End Sub

Sub Hello()
    Debug.Print "hi"
End Sub
"#);
    assert_eq!(out, vec!["hi", "hi"], "both calls must run");
}

/// **BUG 46:** statement separators were not treated as end-of-arguments,
/// so a `:` after `Debug.Print`, after a sub call or after `obj.Method`
/// was swallowed by the argument parser. Measured on `80ed553`:
/// `Err.Clear: …` and `Debug.Print "x": …` both raised
/// `unexpected token in expression: Op(Colon)`.
#[test]
fn bug46_colon_terminates_arguments() {
    let out = run(r#"
Sub Main()
    Dim a As Long
    On Error Resume Next
    Debug.Print "first": a = 6
    Debug.Print "second=" & a
    Err.Clear: a = 7
    Debug.Print "third=" & a
End Sub
"#);
    assert_eq!(
        out,
        vec!["first", "second=6", "third=7"],
        "a colon must end the argument list of the statement before it"
    );
}

/// A real label must still work, and so must `On Error GoTo`.
#[test]
fn bug45_labels_and_on_error_goto_still_work() {
    let out = run(r#"
Sub Main()
    Dim i As Long
    i = 1
    GoTo Skip
    i = 99
Skip:
    Debug.Print "jumped=" & i

    On Error GoTo Handler
    Dim x As Long
    x = 1 / 0
    Debug.Print "unreachable"
    GoTo Done
Handler:
    Debug.Print "caught=" & Err.Number
Done:
    Debug.Print "end"
End Sub
"#);
    assert_eq!(
        out,
        vec!["jumped=1", "caught=11", "end"],
        "labels are targets of GoTo; the fix must not break them"
    );
}

// ══════════════════════════════════════════════════════════════════════
// Misc group — docs/ai/builtins/misc/
// ══════════════════════════════════════════════════════════════════════

// ── BUG 48: `For` turned a typed counter into a Double ───────────────

/// `For i = 1 To …` overwrote a `Dim i As Long` with `Double`.
///
/// Measured on `80ed553`: `TypeName(i)` was `Long` before the loop and
/// `Double` after it. Every function that inspects the argument type then
/// took the wrong branch — this is exactly why `Environ(i)` returned `""`
/// inside a loop but worked outside it.
#[test]
fn bug48_for_keeps_the_declared_integer_type() {
    let out = run(r#"
Sub Main()
    Dim i As Long
    i = 7
    Debug.Print "before=" & TypeName(i)
    For i = 1 To 2
    Next i
    Debug.Print "after=" & TypeName(i)

    Dim j As Integer
    j = 7
    For j = 1 To 2
    Next j
    Debug.Print "int=" & TypeName(j)

    Dim d As Double
    d = 1.5
    For d = 1 To 2
    Next d
    Debug.Print "double=" & TypeName(d)
End Sub
"#);
    assert_eq!(
        out,
        vec!["before=Long", "after=Long", "int=Long", "double=Double"],
        "an integer counter must stay integral; a Double counter stays Double"
    );
}

/// The visible consequence: `Environ(i)` inside a `For` loop.
#[test]
fn bug48_environ_of_a_loop_counter_works() {
    let out = run(r#"
Sub Main()
    Dim i As Long, n As Long
    For i = 1 To 5
        If Environ(i) <> "" Then n = n + 1
    Next i
    Debug.Print "rows_seen=" & n
    Debug.Print "first_has_equals=" & (InStr(Environ(1), "=") > 0)
End Sub
"#);
    assert_eq!(
        out[0], "rows_seen=5",
        "the first five rows must be non-empty"
    );
    assert_eq!(out[1], "first_has_equals=True");
}

// ── BUG 49: MsgBox always returned vbOK ─────────────────────────────

/// `MsgBox` returned `1` for every button set, so
/// `If MsgBox("…", vbYesNo) = vbYes Then` was silently always `False`.
///
/// Microsoft's `MsgBox` page: the buttons group (0–5) decides the return
/// value; icons (16/32/48/64) and default-button flags (256/512/768) do
/// not. The dialog reports its **first** button here, since nobody can
/// click.
#[test]
fn bug49_msgbox_returns_the_documented_button_code() {
    let out = run(r#"
Sub Main()
    Dim r1 As Long, r2 As Long, r3 As Long
    Dim r4 As Long, r5 As Long, r6 As Long
    r1 = MsgBox("a", vbOKOnly)
    r2 = MsgBox("a", vbOKCancel)
    r3 = MsgBox("a", vbAbortRetryIgnore)
    r4 = MsgBox("a", vbYesNoCancel)
    r5 = MsgBox("a", vbYesNo)
    r6 = MsgBox("a", vbRetryCancel)
    Debug.Print r1 & "," & r2 & "," & r3 & "," & r4 & "," & r5 & "," & r6
End Sub
"#);
    // The prompt lines `[MsgBox] a` are printed before each result, so we
    // read the last line — that is the summary.
    assert_eq!(
        out.last().map(|s| s.as_str()),
        Some("1,1,3,6,6,4"),
        "vbOK, vbOK, vbAbort, vbYes, vbYes, vbRetry — got {:?}",
        out
    );
}

/// Icons and the default-button flags must not change the code.
#[test]
fn bug49_msgbox_ignores_icon_and_default_flags() {
    let out = run(r#"
Sub Main()
    Dim a As Long, b As Long, c As Long
    a = MsgBox("a", vbYesNo Or vbCritical Or vbDefaultButton2)
    b = MsgBox("a", vbYesNo Or vbInformation)
    c = MsgBox("a", vbYesNo Or vbSystemModal)
    Debug.Print a & "," & b & "," & c
End Sub
"#);
    assert_eq!(
        out.last().map(|s| s.as_str()),
        Some("6,6,6"),
        "276 And 7 = 4 -> vbYes; the other groups must not leak in — got {:?}",
        out
    );
}

/// The idiom that was silently broken before the fix.
#[test]
fn bug49_msgbox_yesno_branch_is_reachable() {
    let out = run(r#"
Sub Main()
    Dim yes As Long, wrong As Boolean
    yes = MsgBox("delete?", vbYesNo)
    If yes = vbYes Then
        Debug.Print "deleted"
    Else
        Debug.Print "kept"
    End If
    wrong = MsgBox("x") = True
    Debug.Print wrong
End Sub
"#);
    assert!(
        out.contains(&"deleted".to_string()),
        "vbYes must satisfy = vbYes — got {:?}",
        out
    );
    assert_eq!(
        out.last().map(|s| s.as_str()),
        Some("False"),
        "`= True` is wrong: True is -1, vbOK is 1 — got {:?}",
        out
    );
}

// ── BUG 50: ShellWait lost the exit code ────────────────────────────

/// The exit code **is** the result. Before the fix a non-zero code
/// produced `Err 5` and the returned value stayed `0`, so no caller could
/// tell a failure code from success.
///
/// `findstr`/`diff`/`exit 1` return non-zero for perfectly normal
/// outcomes — treating that as an error defeated the whole purpose of
/// having a waiting variant at all.
#[test]
fn bug50_shellwait_returns_the_exit_code_as_a_value() {
    let mut i = Interp::new().allow_shell();
    i.load(
        r#"
Sub Main()
    On Error Resume Next
    Debug.Print "ex0=" & ShellWait("cmd /c exit 0") & " err=" & Err.Number
    Err.Clear
    Debug.Print "ex3=" & ShellWait("cmd /c exit 3") & " err=" & Err.Number
    Err.Clear
    Debug.Print "missing=" & ShellWait("no_such_program_xyz_42") & " err=" & Err.Number
End Sub
"#,
    )
    .expect("load");
    i.call("Main", &[]).expect("call");
    let lines = i.output.borrow().lines.clone();

    assert_eq!(lines[0], "ex0=0 err=0");
    assert_eq!(
        lines[1], "ex3=3 err=0",
        "the exit code must not be lost (was 0 + Err 5)"
    );
    assert!(
        lines[2].ends_with("err=0"),
        "a non-zero exit code is a value, not an Err: {}",
        lines[2]
    );
    assert_ne!(
        lines[2], "missing=0 err=0",
        "a missing program must give a non-zero code"
    );
}

/// An empty command line is harmless: `cmd` starts and returns 0.
#[test]
fn bug50_shellwait_of_an_empty_command_is_zero() {
    let mut i = Interp::new().allow_shell();
    i.load("Sub Main()\n    Debug.Print ShellWait(\"\")\nEnd Sub\n")
        .expect("load");
    i.call("Main", &[]).expect("call");
    let lines = i.output.borrow().lines.clone();
    assert_eq!(lines[0], "0");
}

// ── BUG 51: Shell returned Long instead of Double ───────────────────

/// Microsoft: `Shell` returns **Variant (Double)**. The emulator returned
/// `Long`, so `TypeName`/`VarType` disagreed with Excel.
#[test]
fn bug51_shell_returns_double() {
    let out = run(r#"
Sub Main()
    Dim pid
    pid = Shell("cmd /c exit 0")
    Debug.Print TypeName(pid)
    Debug.Print VarType(pid)
    Debug.Print pid
End Sub
"#);
    assert_eq!(out[0], "Double", "Shell is Variant (Double) in Excel");
    assert_eq!(out[1], "5", "varDouble = 5");
    assert_eq!(out[2], "0", "silent 0 when shell is disabled");
}

// ── BUG 52: Environ(n) did not exist ────────────────────────────────

/// Microsoft's `Environ(n)` returns the whole `"NAME=value"` row at a
/// 1-based position. The emulator returned `""` for every number, so
/// Microsoft's own walk-the-table example never ran.
#[test]
fn bug52_environ_numeric_form_returns_whole_rows() {
    let out = run(r#"
Sub Main()
    Dim row As String
    row = Environ(1)
    Debug.Print "has_equals=" & (InStr(row, "=") > 0)
    Debug.Print "not_empty=" & (Len(row) > 0)
    Debug.Print "stable=" & (Environ(1) = row)
    Debug.Print "zero=[" & Environ(0) & "]"
    Debug.Print "negative=[" & Environ(-3) & "]"
    Debug.Print "huge=[" & Environ(999999) & "]"
End Sub
"#);
    assert_eq!(
        out,
        vec![
            "has_equals=True",
            "not_empty=True",
            "stable=True",
            "zero=[]",
            "negative=[]",
            "huge=[]",
        ],
        "Environ(n) is 1-based, returns NAME=value, and '' out of range"
    );
}

/// The fake `=C:` / `=::` pseudo-variables that `cmd` exposes must not
/// appear — Excel does not show them, and they broke the table walk.
#[test]
fn bug52_environ_table_skips_cmd_pseudo_variables() {
    let out = run(r#"
Sub Main()
    Dim i As Long, rows As Long, bad As Long
    For i = 1 To 300
        If Environ(i) = "" Then Exit For
        rows = rows + 1
        If InStr(Environ(i), "=") = 0 Then bad = bad + 1
        If Left(Environ(i), 1) = "=" Then bad = bad + 1
    Next i
    Debug.Print "rows_gt0=" & (rows > 0)
    Debug.Print "contiguous=" & (Environ(rows) <> "" And Environ(rows + 1) = "")
    Debug.Print "no_bad_rows=" & (bad = 0)
End Sub
"#);
    assert_eq!(out[0], "rows_gt0=True");
    assert_eq!(
        out[1], "contiguous=True",
        "row n is non-empty and row n+1 is empty"
    );
    assert_eq!(out[2], "no_bad_rows=True", "no `=C:` style rows");
}

/// `Environ("NAME")` — value only (no `NAME=` prefix), missing is `""`,
/// and the lookup is case-insensitive.
#[test]
fn bug52_environ_name_form() {
    let out = run(r#"
Sub Main()
    Debug.Print "missing=[" & Environ("NO_SUCH_VAR_XYZ") & "]"
    Debug.Print "ci=" & (Environ("path") = Environ("PATH"))
    Debug.Print "not_empty=" & (Len(Environ("PATH")) > 0)
    Debug.Print "no_prefix=" & (Left(Environ("PATH"), 5) <> "PATH=")
End Sub
"#);
    assert_eq!(
        out,
        vec!["missing=[]", "ci=True", "not_empty=True", "no_prefix=True",]
    );
}

/// `TEMP`/`TMP` are redirected to the sandbox (a deliberate deviation).
#[test]
fn bug52_environ_temp_is_the_sandbox() {
    let dir = files_dir("environ_temp");
    let mut i = Interp::with_sandbox(&dir);
    i.load(
        r#"
Sub Main()
    Debug.Print Environ("TEMP")
    Debug.Print "same=" & (Environ("TEMP") = Environ("TMP"))
End Sub
"#,
    )
    .expect("load");
    i.call("Main", &[]).expect("call");
    let lines = i.output.borrow().lines.clone();

    assert_eq!(lines.last().map(|s| s.as_str()), Some("same=True"));
    assert!(
        lines[0].contains("vba_doc_environ_temp_"),
        "TEMP must be the sandbox path, got {:?}",
        lines[0]
    );
    assert!(
        !lines[0].eq_ignore_ascii_case(&std::env::var("TEMP").unwrap_or_default()),
        "TEMP must NOT be the real %TEMP%: {:?}",
        lines[0]
    );
}

// ── BUG 53: InputBox is String and "" (not Null) ────────────────────

/// Nobody can type, so `InputBox` always reports Cancel — a zero-length
/// **String**. The declared type is `String`, not `Null`, and the
/// `default` argument cannot prefill anything.
#[test]
fn bug53_inputbox_is_an_empty_string() {
    let out = run(r#"
Sub Main()
    Dim s As String, v1 As String, v2 As String, v3 As String
    Dim isN As Boolean, isEmptyV As Boolean
    s = InputBox("your name")
    v1 = "[" & s & "]"
    v2 = "len=" & Len(s)
    isN = IsNull(InputBox("x"))
    isEmptyV = IsEmpty(InputBox("x"))
    v3 = InputBox("p", "t", "dflt")
    Debug.Print v1
    Debug.Print v2
    Debug.Print "isnull=" & isN
    Debug.Print "isempty=" & isEmptyV
    Debug.Print "default_ignored=[" & v3 & "]"
End Sub
"#);
    let tail: Vec<&str> = out.iter().rev().take(5).map(|s| s.as_str()).rev().collect();
    assert_eq!(
        tail,
        vec![
            "[]",
            "len=0",
            "isnull=False",
            "isempty=False",
            "default_ignored=[]",
        ],
        "InputBox is always a zero-length String here — got {:?}",
        out
    );
}

/// The prompt is printed as `[InputBox] …` so a run leaves a trace.
#[test]
fn bug53_inputbox_prints_the_prompt() {
    let out = run(r#"
Sub Main()
    InputBox "what is your name?"
End Sub
"#);
    assert_eq!(out, vec!["[InputBox] what is your name?"]);
}

// ── BUG 54: Beep / DoEvents are no-ops that still parse ─────────────

/// Both exist so real code parses; both do nothing and return `Empty`.
/// A test runner must not beep, and there is no message pump.
#[test]
fn bug54_beep_and_doevents_are_silent_noops() {
    let out = run(r#"
Sub Main()
    Beep
    DoEvents
    Debug.Print "reached"
    Debug.Print "beep=" & IsEmpty(Beep())
    Debug.Print "doevents=" & IsEmpty(DoEvents())
    Debug.Print "beep_type=" & TypeName(Beep)
End Sub
"#);
    assert_eq!(
        out,
        vec!["reached", "beep=True", "doevents=True", "beep_type=Empty"],
        "no output, Empty value, and the statements still run"
    );
}

/// `Shell` with shell disabled is a silent 0 — `If Shell(x) = 0 Then`
/// must not abort a run.
#[test]
fn bug54_shell_disabled_is_a_silent_zero() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Debug.Print Shell("cmd /c exit 0")
    Debug.Print "err=" & Err.Number
    Debug.Print Shell("")
End Sub
"#);
    assert_eq!(
        out,
        vec!["0", "err=0", "0"],
        "disabled shell returns 0 without raising"
    );
}

/// `MsgBox` prints the prompt so a run leaves a trace of what was asked.
#[test]
fn bug54_msgbox_prints_the_prompt() {
    let out = run(r#"
Sub Main()
    MsgBox "saved"
End Sub
"#);
    assert_eq!(out, vec!["[MsgBox] saved"]);
}

// ══════════════════════════════════════════════════════════════════════
// Constants group — docs/ai/constants/
//
// Every constant the emulator ships is printed at least once. The point
// is not that the number is right for Excel (some enums have arbitrary
// values) but that the value **exists** and is the documented one.
// ══════════════════════════════════════════════════════════════════════

// ── BUG 55: `xlValue` was `xlavalue` (a silent typo) ─────────────────

/// The `CONSTANTS` table had `"xlavalue"`, so `xlValue` evaluated to
/// `Empty` while `xlCategory` right next to it worked.
///
/// This is the nastiest kind of bug in this project: **no error, no
/// warning** — `IsEmpty(xlValue)` is `True` and `Debug.Print xlValue`
/// prints an empty line. Found by printing every constant.
#[test]
fn bug55_xlvalue_is_not_empty() {
    let out = run(r#"
Sub Main()
    Debug.Print IsEmpty(xlValue)
    Debug.Print xlValue
    Debug.Print IsEmpty(xlCategory)
    Debug.Print xlCategory
End Sub
"#);
    assert_eq!(
        out,
        vec!["False", "1", "False", "2"],
        "xlValue must be 1 (XlAxisType), not Empty"
    );
}

/// The failure mode, pinned: an unknown constant is `Empty` with no
/// error at all. `--lint` only notices it under `Option Explicit` (L2).
#[test]
fn bug55_unknown_constant_is_empty_without_an_error() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Debug.Print IsEmpty(xlLegend)
    Debug.Print Err.Number
    Debug.Print TypeName(xlLegend)
    Debug.Print "[" & xlLegend & "]"
End Sub
"#);
    assert_eq!(
        out,
        vec!["True", "0", "Empty", "[]"],
        "an unknown constant is Empty and raises nothing"
    );
}

// ── BUG 56: `Weekday` rejected `vbUseSystem` (0) ────────────────────

/// `vbUseSystem` and `vbUseSystemDayOfWeek` are both **0** — the
/// documented "take the base from the locale" value. `Weekday` rejected
/// `0` with `firstdayofweek must be 1..7 (got 0)` and **aborted the whole
/// run**, so the constant the emulator exported could not be used.
#[test]
fn bug56_weekday_accepts_vbusesystem() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Debug.Print Weekday(#3/15/2024#, vbUseSystem)
    Debug.Print Err.Number
    Debug.Print Weekday(#3/15/2024#, vbUseSystemDayOfWeek)
    Debug.Print Weekday(#3/15/2024#, 0)
    Debug.Print Weekday(#3/15/2024#)
    Err.Clear
    Debug.Print WeekdayName(1, False, vbUseSystem)
    Debug.Print Err.Number
End Sub
"#);
    assert_eq!(
        out,
        vec!["6", "0", "6", "6", "6", "Sunday", "0"],
        "vbUseSystem (0) means Sunday-first here and must not raise"
    );
}

/// A genuinely out-of-range base is still an error — the fix must not
/// swallow bad input.
#[test]
fn bug56_weekday_still_rejects_a_bad_base() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim n As Long
    n = Weekday(#3/15/2024#, 9)
    Debug.Print Err.Number <> 0
End Sub
"#);
    assert_eq!(out, vec!["True"], "9 is not a weekday base");
}

/// **Every** constant must resolve to a non-`Empty` value.
///
/// This is the test that would have caught `xlavalue`: it prints
/// `IsEmpty(x)` for the whole table, so a typo in *any* name shows up as
/// `True` no matter which group it belongs to.
#[test]
fn bug55_every_shipped_constant_resolves() {
    // Grouped exactly as `_all.md` documents them (72 vb + 47 xl + 8 ad).
    let groups = [
        "vbNullString,vbCrLf,vbNewLine,vbCr,vbLf,vbTab,vbBack,vbFormFeed,vbVerticalTab",
        "vbObjectError",
        "vbOKOnly,vbOKCancel,vbAbortRetryIgnore,vbYesNoCancel,vbYesNo,vbRetryCancel",
        "vbCritical,vbQuestion,vbExclamation,vbInformation",
        "vbOK,vbCancel,vbAbort,vbRetry,vbIgnore,vbYes,vbNo",
        "vbEmpty,vbNull,vbInteger,vbLong,vbSingle,vbDouble,vbCurrency,vbDate,vbString,\
vbObject,vbError,vbBoolean,vbVariant,vbDataObject,vbDecimal,vbByte,vbArray",
        "vbSunday,vbMonday,vbTuesday,vbWednesday,vbThursday,vbFriday,vbSaturday,\
vbUseSystem,vbUseSystemDayOfWeek",
        "vbNormal,vbReadOnly,vbHidden,vbSystem,vbVolume,vbDirectory,vbArchive,vbAlias",
        "vbBlack,vbRed,vbGreen,vbYellow,vbBlue,vbMagenta,vbCyan,vbWhite",
        "vbBinaryCompare,vbTextCompare,vbDatabaseCompare",
        "xlByRows,xlByColumns,xlNext,xlPrevious,xlWhole,xlPart,xlFormulas,xlValues,xlComments",
        "xlUp,xlDown,xlToLeft,xlToRight,xlShiftDown,xlShiftToRight",
        "xlDelimited,xlFixedWidth",
        "xlSheetHidden,xlSheetHiddenVisible,xlSheetVeryHidden,xlSheetVisible",
        "xlOpenXMLWorkbook,xlOpenXMLWorkbookMacroEnabled,xlWorkbookNormal",
        "xlThin,xlContinuous,xlNone,xlAutomatic",
        "xlAscending,xlDescending",
        "xlCalculationManual,xlCalculationAutomatic",
        "xlCategory,xlValue",
        "xlLocationAsNewSheet,xlLocationAsObject",
        "xlCellTypeVisible,xlCellTypeBlank,xlCellTypeLastCell,xlCellTypeConstants,\
xlCellTypeFormulas",
        "xlAnd,xlOr",
        "xlEdgeLeft,xlEdgeTop,xlEdgeBottom,xlEdgeRight",
        "adOpenForwardOnly,adOpenKeyset,adOpenDynamic,adOpenStatic",
        "adLockReadOnly,adLockPessimistic,adLockOptimistic,adLockBatchOptimistic",
    ];

    let mut names: Vec<&str> = Vec::new();
    for group in groups {
        for n in group.split(',') {
            if !n.is_empty() {
                names.push(n);
            }
        }
    }

    // 72 vb* + 47 xl* + 8 ad*
    assert_eq!(names.len(), 127, "the documented count is 127");

    // One program that prints `name=<IsEmpty>` for every constant.
    let mut src = String::from("Sub Main()\n");
    for n in &names {
        src.push_str(&format!("    Debug.Print \"{}=\" & IsEmpty({})\n", n, n));
    }
    src.push_str("End Sub\n");

    let out = run(&src);

    let empties: Vec<String> = out
        .iter()
        .filter(|l| l.ends_with("=True"))
        .cloned()
        .collect();
    assert!(
        empties.is_empty(),
        "these constants are Empty (misspelled or missing):\n  {}",
        empties.join("\n  ")
    );
    assert_eq!(out.len(), names.len(), "one line per constant");
}

/// The individual values, in the groups the docs use, so a **wrong number**
/// (not just a missing one) is caught too.
#[test]
fn bug55_constant_values_are_the_documented_ones() {
    let out = run(r#"
Sub Main()
    Debug.Print Len(vbCrLf) & "," & Asc(vbCr) & "," & Asc(vbLf) & "," & Asc(vbTab)
    Debug.Print vbObjectError
    Debug.Print vbOKOnly & "," & vbOKCancel & "," & vbAbortRetryIgnore & "," & vbYesNoCancel & "," & vbYesNo & "," & vbRetryCancel
    Debug.Print vbCritical & "," & vbQuestion & "," & vbExclamation & "," & vbInformation
    Debug.Print vbOK & "," & vbCancel & "," & vbAbort & "," & vbRetry & "," & vbIgnore & "," & vbYes & "," & vbNo
    Debug.Print vbEmpty & "," & vbNull & "," & vbLong & "," & vbDouble & "," & vbDate & "," & vbString & "," & vbBoolean & "," & vbByte & "," & vbArray
    Debug.Print vbSunday & "," & vbMonday & "," & vbSaturday & "," & vbUseSystem
    Debug.Print vbNormal & "," & vbReadOnly & "," & vbDirectory & "," & vbArchive & "," & vbAlias
    Debug.Print vbBlack & "," & vbRed & "," & vbGreen & "," & vbBlue & "," & vbWhite
    Debug.Print vbBinaryCompare & "," & vbTextCompare & "," & vbDatabaseCompare
    Debug.Print xlUp & "," & xlDown & "," & xlToLeft & "," & xlToRight
    Debug.Print xlFormulas & "," & xlValues & "," & xlComments
    Debug.Print xlSheetHidden & "," & xlSheetVisible & "," & xlSheetVeryHidden
    Debug.Print xlOpenXMLWorkbook & "," & xlOpenXMLWorkbookMacroEnabled & "," & xlWorkbookNormal
    Debug.Print xlNone & "," & xlAutomatic
    Debug.Print xlCategory & "," & xlValue
    Debug.Print xlAnd & "," & xlOr
    Debug.Print xlEdgeLeft & "," & xlEdgeTop & "," & xlEdgeBottom & "," & xlEdgeRight
    Debug.Print adOpenForwardOnly & "," & adOpenKeyset & "," & adOpenDynamic & "," & adOpenStatic
    Debug.Print adLockReadOnly & "," & adLockPessimistic & "," & adLockOptimistic & "," & adLockBatchOptimistic
End Sub
"#);
    assert_eq!(
        out,
        vec![
            "2,13,10,9",
            "-2147221504",
            "0,1,2,3,4,5",
            "16,32,48,64",
            "1,2,3,4,5,6,7",
            "0,1,3,5,7,8,11,17,8192",
            "1,2,7,0",
            "0,1,16,32,64",
            "0,255,65280,16711680,16777215",
            "0,1,2",
            "-4162,-4121,-4159,-4161",
            "-4123,-4163,-4144",
            "0,-1,2",
            "51,52,-4143",
            "-4142,-4105",
            "2,1",
            "1,2",
            "7,8,9,10",
            "0,1,2,3",
            "1,2,3,4",
        ],
        "a constant's value changed — update the docs and this test together"
    );
}

/// Constants behave like ordinary `Long` values and their names are
/// case-insensitive.
#[test]
fn bug55_constants_are_plain_longs() {
    let out = run(r#"
Sub Main()
    Debug.Print TypeName(vbYesNo)
    Debug.Print VarType(vbYesNo)
    Debug.Print xlUp + 100
    Debug.Print xlUp = xlup
    Debug.Print vbReadOnly Or vbArchive
    Dim d As Long
    d = xlUp
    Debug.Print d
End Sub
"#);
    assert_eq!(
        out,
        vec!["Long", "3", "-4062", "True", "33", "-4162"],
        "constants are Long, case-insensitive, usable in expressions"
    );
}

/// `TypeName(1)` is `Long` here, not `Integer` — the documented limitation
/// (see `constants/vb-enums.md`). Pinned because it is a difference from
/// Excel that the docs call out.
#[test]
fn bug55_integer_literals_are_long() {
    let out = run(r#"
Sub Main()
    Debug.Print TypeName(1)
    Debug.Print VarType(1)
    Debug.Print vbInteger
    Debug.Print VarType(1) = vbInteger
    Dim i As Integer
    i = 1
    Debug.Print TypeName(i)
End Sub
"#);
    assert_eq!(
        out,
        vec!["Long", "3", "2", "False", "Long"],
        "every integer is a Long here (Excel would say Integer / 2)"
    );
}

/// `xl*` constants share values across enums — documented so nobody
/// "fixes" them by making them distinct.
#[test]
fn bug55_xl_constants_with_shared_values() {
    let out = run(r#"
Sub Main()
    Debug.Print xlAutomatic = xlCalculationAutomatic
    Debug.Print xlFormulas = xlCellTypeFormulas
    Debug.Print xlSheetVisible = True
    Debug.Print xlNone <> 0
End Sub
"#);
    assert_eq!(
        out,
        vec!["True", "True", "True", "True"],
        "-4105 and -4123 are shared; xlSheetVisible is -1; xlNone is not 0"
    );
}

/// The constants the docs list as **absent** really are absent — if one is
/// added later, this test fails and the docs must be updated.
#[test]
fn bug55_documented_missing_constants_are_still_missing() {
    let out = run(r#"
Sub Main()
    Debug.Print IsEmpty(xlCenter) & "," & IsEmpty(xlSum) & "," & IsEmpty(xlA1) & "," & IsEmpty(xlDash)
    Debug.Print IsEmpty(xlMaximized) & "," & IsEmpty(xlPasteValues) & "," & IsEmpty(xlYes)
    Debug.Print IsEmpty(xlPortrait) & "," & IsEmpty(xlSolid) & "," & IsEmpty(xlEqual) & "," & IsEmpty(xlLegend)
    Debug.Print IsEmpty(vbDefaultButton2) & "," & IsEmpty(vbSystemModal) & "," & IsEmpty(vbMsgBoxHelpButton)
End Sub
"#);
    assert_eq!(
        out,
        vec![
            "True,True,True,True",
            "True,True,True",
            "True,True,True,True",
            "True,True,True",
        ],
        "these are documented as NOT shipped — update constants/*.md if they appear"
    );
}

/// `RGB()` is not implemented — documented in `constants/vb-color.md`.
#[test]
fn bug55_rgb_function_does_not_exist() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim c
    c = RGB(255, 0, 0)
    Debug.Print Err.Number
    Debug.Print IsEmpty(c)
End Sub
"#);
    assert_eq!(
        out,
        vec!["35", "True"],
        "RGB() raises Err 35 (unknown procedure) — use the vb* constants"
    );
}

// ══════════════════════════════════════════════════════════════════════
// Syntax group — docs/ai/syntax/
// ══════════════════════════════════════════════════════════════════════

// ── BUG 57: operator precedence (`^` and `Not`) ──────────────────────

/// `^` is **right-associative** and binds tighter than unary minus.
///
/// Measured before the fix: `2 ^ 3 ^ 2` → `64` (left-assoc) and
/// `-2 ^ 2` → `4`, while VBA gives `512` and `-4`.
/// (learn.microsoft.com, Operator precedence: the table puts
/// Exponentiation above Negation, and `^` is right-associative.)
#[test]
fn bug57_pow_is_right_associative() {
    let out = run(r#"
Sub Main()
    Debug.Print 2 ^ 3 ^ 2
    Debug.Print (2 ^ 3) ^ 2
    Debug.Print 2 ^ (3 ^ 2)
End Sub
"#);
    assert_eq!(
        out,
        vec!["512", "64", "512"],
        "2 ^ 3 ^ 2 must be 2 ^ (3 ^ 2) = 512; parentheses override"
    );
}

/// `^` outranks unary minus, so `-2 ^ 2` is `-(2 ^ 2)`, not `(-2) ^ 2`.
#[test]
fn bug57_unary_minus_is_below_pow() {
    let out = run(r#"
Sub Main()
    Debug.Print -2 ^ 2
    Debug.Print (-2) ^ 2
    Debug.Print 2 * 3 ^ 2
    Debug.Print 2 ^ 3 * 2
End Sub
"#);
    assert_eq!(
        out,
        vec!["-4", "4", "18", "16"],
        "-2^2 = -4; ^ binds tighter than * too"
    );
}

/// `Not` is a **logical** operator — it sits *below* the comparisons, so
/// `Not a = b` is `Not (a = b)`. Before the fix it was a unary operator at
/// the primary level and `Not 1 = 2` gave `False` instead of `True`.
#[test]
fn bug57_not_is_below_comparisons() {
    let out = run(r#"
Sub Main()
    Debug.Print Not 1 = 2
    Debug.Print Not (1 = 2)
    Debug.Print (Not 1) = 2
    Debug.Print Not True
    Debug.Print Not 10
End Sub
"#);
    assert_eq!(
        out,
        vec!["True", "True", "False", "False", "-11"],
        "Not binds over the whole comparison; on integers it is bitwise"
    );
}

/// `Not` must still combine with the lower logical operators:
/// `Not a = b And c` is `(Not (a = b)) And c`.
#[test]
fn bug57_not_composes_with_and_or() {
    let out = run(r#"
Sub Main()
    Debug.Print Not True And False
    Debug.Print True And False Or True
    Debug.Print True Xor True Xor True
    Debug.Print False Or False Xor True
    Debug.Print (10 And 8) Or 1
    Debug.Print 255 Xor 15 And 15
End Sub
"#);
    assert_eq!(
        out,
        vec!["False", "True", "True", "True", "9", "240"],
        "And above Or above Xor; Not above And"
    );
}

// ── BUG 58: `Erase` destroyed a fixed-size array ─────────────────────

/// Microsoft (`Erase` statement): *"Erase recovers no memory for
/// fixed-size arrays."* The elements are **reset**, the array stays.
///
/// Before the fix `Erase` was compiled to `Assign { value: Empty }`, so a
/// fixed array disappeared and `LBound(a)` raised `Err 13`.
#[test]
fn bug58_erase_keeps_a_fixed_array() {
    let out = run(r#"
Sub Main()
    Dim n(1 To 3) As Long
    n(1) = 10
    n(3) = 30
    Erase n
    Debug.Print IsArray(n)
    Debug.Print LBound(n) & ".." & UBound(n)
    Debug.Print n(1) & "," & n(3)
End Sub
"#);
    assert_eq!(
        out,
        vec!["True", "1..3", "0,0"],
        "a fixed numeric array keeps its bounds and zeroes its elements"
    );
}

/// The element value follows the array's type, exactly as Microsoft lists:
/// numeric → 0, variable-length String → `""`, Variant → `Empty`.
#[test]
fn bug58_erase_zeroes_by_type() {
    let out = run(r#"
Sub Main()
    Dim s(1 To 2) As String
    s(1) = "x"
    Erase s
    Debug.Print Len(s(1))
    Debug.Print LBound(s) & ".." & UBound(s)

    Dim v(0 To 1)
    v(0) = 5
    Erase v
    Debug.Print IsEmpty(v(0))
    Debug.Print LBound(v) & ".." & UBound(v)
End Sub
"#);
    assert_eq!(
        out,
        vec!["0", "1..2", "True", "0..1"],
        "String resets to \"\", Variant to Empty, bounds kept"
    );
}

/// A **dynamic** array is freed — it stays an array value but becomes
/// empty, so `UBound` is `-1` (not an error) and `ReDim` is required
/// before it can be used again.
#[test]
fn bug58_erase_frees_a_dynamic_array() {
    let out = run(r#"
Sub Main()
    Dim d() As Long
    ReDim d(0 To 2)
    d(0) = 7
    Debug.Print UBound(d)
    Erase d
    Debug.Print IsArray(d)
    Debug.Print UBound(d)
    ReDim d(0 To 1)
    Debug.Print UBound(d)
End Sub
"#);
    assert_eq!(
        out,
        vec!["2", "True", "-1", "1"],
        "after Erase the dynamic array is empty (UBound -1); ReDim restores it"
    );
}

// ── Statements and keywords — verified behaviour ─────────────────────

/// The statement forms `syntax/statements/_all.md` documents, in one run.
#[test]
fn syntax_statement_forms_work() {
    let out = run(r#"
Option Explicit

Private Enum Colour
    Red = 1
    Green = 2
End Enum

Private Type Point
    x As Long
    y As Long
End Type

Private Const LIMIT As Long = 10

Private Function Square(n As Long) As Long
    Square = n * n
End Function

Private Sub Hello(name As String)
    Debug.Print "hello " & name
End Sub

Sub Main()
    Dim a As Long
    a = 5
    Dim p As Point
    p.x = 1
    p.y = 2
    Debug.Print p.x & "," & p.y
    Debug.Print Red & "," & Green
    Debug.Print LIMIT

    Dim arr(1 To 3) As Long
    arr(1) = 10
    Dim dyn() As Long
    ReDim dyn(0 To 1)
    dyn(0) = 7
    ReDim Preserve dyn(0 To 2)
    Debug.Print arr(1) & "," & dyn(0) & "," & UBound(dyn)

    If a = 5 Then Debug.Print "if-one-line"
    If a = 6 Then
        Debug.Print "no"
    ElseIf a = 5 Then
        Debug.Print "elseif"
    Else
        Debug.Print "no"
    End If

    Select Case a
        Case 1: Debug.Print "one"
        Case 4 To 6: Debug.Print "range"
        Case Else: Debug.Print "other"
    End Select

    Dim i As Long, sum As Long
    For i = 1 To 3: sum = sum + i: Next i
    Debug.Print "for=" & sum
    sum = 0
    For Each i In Array(1, 2, 3): sum = sum + i: Next
    Debug.Print "each=" & sum
    i = 0
    Do While i < 3: i = i + 1: Loop
    Debug.Print "do-while=" & i
    i = 0
    Do: i = i + 1: Loop Until i = 2
    Debug.Print "do-until=" & i
    i = 0
    While i < 2: i = i + 1: Wend
    Debug.Print "wend=" & i

    Debug.Print Square(4)
    Hello "Ada"
    Call Hello("Bob")
End Sub
"#);
    assert_eq!(
        out,
        vec![
            "1,2",
            "1,2",
            "10",
            "10,7,2",
            "if-one-line",
            "elseif",
            "range",
            "for=6",
            "each=6",
            "do-while=3",
            "do-until=2",
            "wend=2",
            "16",
            "hello Ada",
            "hello Bob",
        ],
        "every documented statement form must run"
    );
}

/// `Version` and `Step` are the only contextual keywords: usable as
/// variable names **and** as keywords.
#[test]
fn syntax_contextual_keywords_are_usable_as_names() {
    let out = run(r#"
Sub Main()
    Dim version As Long
    version = 3
    Debug.Print version
    Dim step As Long
    step = 4
    Debug.Print step
    Dim i As Long
    For i = 1 To 4 Step 2
        Debug.Print i
    Next i
End Sub
"#);
    assert_eq!(out, vec!["3", "4", "1", "3"]);
}

/// The names `_all.md` lists as "not keywords" really are free.
#[test]
fn syntax_documented_non_keywords_are_free_names() {
    let out = run(r#"
Sub Main()
    Dim value As Long, count As Long, index As Long
    Dim result As Long, data As Long, key As Long
    value = 1 : count = 2 : index = 3 : result = 4 : data = 5 : key = 6
    Debug.Print value & count & index & result & data & key
    Dim string As String, length As Long
    string = "s" : length = 1
    Debug.Print string & length
    Dim values As Long, items As Long, name As String, path As String
    values = 2 : items = 7 : name = "n" : path = "p"
    Debug.Print values & items & name & path
End Sub
"#);
    assert_eq!(out, vec!["123456", "s1", "27np"]);
}

/// A hard keyword as a variable name is a parse error — and the message
/// says why.
#[test]
fn syntax_reserved_keyword_cannot_be_a_name() {
    let mut i = Interp::new();
    let err = i
        .load("Sub Main()\n    Dim then As Long\nEnd Sub\n")
        .expect_err("`then` is reserved");
    let msg = format!("{}", err);
    assert!(
        msg.contains("reserved keyword") || msg.contains("Then"),
        "expected a reserved-keyword message, got: {}",
        msg
    );
}

/// `Eqv` / `Imp` are **not operators** here — the parser stops with an
/// identifier. Documented in `syntax/keywords/_all.md`.
#[test]
fn syntax_eqv_and_imp_are_not_operators() {
    let mut i = Interp::new();
    let err = i
        .load("Sub Main()\n    Debug.Print (True Eqv True)\nEnd Sub\n")
        .expect_err("Eqv is not an operator");
    let msg = format!("{}", err);
    assert!(msg.contains("Eqv"), "the error must name Eqv, got: {}", msg);
}

/// `Debug.Print` with a list of expressions concatenates without
/// separators — which is why `a Eqv b` printed `TrueTrue` rather than
/// erroring in the plain form.
#[test]
fn syntax_debug_print_concatenates_a_list() {
    let out = run(r#"
Sub Main()
    Debug.Print True Eqv True
End Sub
"#);
    assert_eq!(
        out,
        vec!["TrueTrue"],
        "three expressions, no separators — a silent surprise, not a value"
    );
}

/// Line continuation with `_` joins lines.
#[test]
fn syntax_line_continuation_works() {
    let out = run(r#"
Sub Main()
    Dim total As Long
    total = 1 + 2 + _
            3
    Debug.Print total
End Sub
"#);
    assert_eq!(out, vec!["6"]);
}

// ══════════════════════════════════════════════════════════════════════
// Examples group — docs/ai/examples/
//
// Each test runs one of the documented examples and checks the output the
// page shows. If the page and the binary disagree, one of them is wrong.
// ══════════════════════════════════════════════════════════════════════

/// `examples/hello.md` — the whole program, verbatim.
#[test]
fn example_hello_matches_the_page() {
    let out = run(r#"
Option Explicit

Sub Main()
    Dim i As Long, sum As Long
    For i = 1 To 10
        sum = sum + i
    Next i
    Debug.Print "sum 1..10 = " & sum

    Debug.Print "fizz(15) = " & FizzBuzz(15)
    Debug.Print "fizz(7)  = " & FizzBuzz(7)

    Debug.Print "factorial(6) = " & Factorial(6)

    Debug.Print "Int(-3.7) = " & Int(-3.7)
    Debug.Print "Fix(-3.7) = " & Fix(-3.7)
    Debug.Print "CInt(2.5) = " & CInt(2.5)
End Sub

Function FizzBuzz(n As Long) As String
    If n Mod 15 = 0 Then
        FizzBuzz = "FizzBuzz"
    ElseIf n Mod 3 = 0 Then
        FizzBuzz = "Fizz"
    ElseIf n Mod 5 = 0 Then
        FizzBuzz = "Buzz"
    Else
        FizzBuzz = CStr(n)
    End If
End Function

Function Factorial(n As Long) As Long
    If n <= 1 Then
        Factorial = 1
    Else
        Factorial = n * Factorial(n - 1)
    End If
End Function
"#);
    assert_eq!(
        out,
        vec![
            "sum 1..10 = 55",
            "fizz(15) = FizzBuzz",
            "fizz(7)  = 7",
            "factorial(6) = 720",
            "Int(-3.7) = -4",
            "Fix(-3.7) = -3",
            "CInt(2.5) = 2",
        ]
    );
}

/// `examples/text-transform.md` — the string functions, verbatim.
#[test]
fn example_text_transform_matches_the_page() {
    let out = run(r#"
Sub Main()
    Dim s As String
    s = "  Hello,   World  "

    Debug.Print "[" & Trim(s) & "]"
    Debug.Print "[" & LTrim(s) & "]"
    Debug.Print "[" & RTrim(s) & "]"
    Debug.Print UCase("abc") & " / " & LCase("ABC")

    Debug.Print "left = " & Left("abcdef", 3)
    Debug.Print "right = " & Right("abcdef", 2)
    Debug.Print "mid = " & Mid("abcdef", 2, 3)
    Debug.Print "rev = " & StrReverse("abc")

    Debug.Print "instr = " & InStr("banana", "na")
    Debug.Print "instrrev = " & InStrRev("banana", "na")

    Dim parts As Variant
    parts = Split("a,b,,c", ",")
    Debug.Print "split count = " & (UBound(parts) - LBound(parts) + 1)
    Debug.Print "empty part = [" & parts(2) & "]"
    Debug.Print "join = " & Join(parts, "|")

    Debug.Print "replace = " & Replace("a-b-c", "-", "+")
    Debug.Print "replace2 = " & Replace("aaaa", "aa", "b")

    Debug.Print "pad = [" & String(3, "x") & "]"
    Debug.Print "space = [" & Space(2) & "]"

    Debug.Print "like1 = " & ("report_2024.csv" Like "*.csv")
    Debug.Print "like2 = " & ("report_2024.csv" Like "report_????.csv")

    Debug.Print "cmp_ci = " & StrComp("abc", "ABC", vbTextCompare)
    Debug.Print "cmp_cs = " & StrComp("abc", "ABC", vbBinaryCompare)
End Sub
"#);
    assert_eq!(
        out,
        vec![
            "[Hello,   World]",
            "[Hello,   World  ]",
            "[  Hello,   World]",
            "ABC / abc",
            "left = abc",
            "right = ef",
            "mid = bcd",
            "rev = cba",
            "instr = 3",
            "instrrev = 5",
            "split count = 4",
            "empty part = []",
            "join = a|b||c",
            "replace = a+b+c",
            "replace2 = bb",
            "pad = [xxx]",
            "space = [  ]",
            "like1 = True",
            "like2 = True",
            "cmp_ci = 0",
            "cmp_cs = 1",
        ]
    );
}

/// `examples/date-report.md` — dates, verbatim.
#[test]
fn example_date_report_matches_the_page() {
    let out = run(r#"
Sub Main()
    Dim startDate As Date, endDate As Date
    startDate = DateSerial(2024, 1, 31)
    endDate = DateSerial(2024, 3, 15)

    Debug.Print "start = " & Format(startDate, "yyyy-mm-dd")
    Debug.Print "end   = " & Format(endDate, "yyyy-mm-dd")
    Debug.Print "start+1m = " & Format(DateAdd("m", 1, startDate), "yyyy-mm-dd")
    Debug.Print "days = " & DateDiff("d", startDate, endDate)
    Debug.Print "months = " & DateDiff("m", startDate, endDate)
    Debug.Print "year = " & Year(endDate)
    Debug.Print "month = " & Month(endDate)
    Debug.Print "day = " & Day(endDate)
    Debug.Print "weekday = " & Weekday(endDate)
    Debug.Print "weekday_mon = " & Weekday(endDate, vbMonday)
    Debug.Print "name = " & WeekdayName(Weekday(endDate), False, vbSunday)
    Dim y As Long, m As Long
    y = 2024: m = 2
    Debug.Print "feb last = " & Format(DateSerial(y, m + 1, 0), "yyyy-mm-dd")
    Debug.Print "feb29 exists = " & IsDate("2024-02-29")
    Debug.Print "feb30 valid = " & IsDate(DateSerial(2024, 2, 30))
    Debug.Print "month name = " & MonthName(3)
    Debug.Print "short = " & MonthName(3, True)
End Sub
"#);
    assert_eq!(
        out,
        vec![
            "start = 2024-01-31",
            "end   = 2024-03-15",
            "start+1m = 2024-02-29",
            "days = 44",
            "months = 2",
            "year = 2024",
            "month = 3",
            "day = 15",
            "weekday = 6",
            "weekday_mon = 5",
            "name = Friday",
            "feb last = 2024-02-29",
            "feb29 exists = True",
            "feb30 valid = True",
            "month name = March",
            "short = Mar",
        ]
    );
}

// ── BUG 59: a method calling a sibling method lost the field write ───

/// A class method that calls another method of the **same object**
/// silently lost the inner method's field writes.
///
/// Measured before the fix: `TryWithdraw(20)` returned `True` but the
/// balance stayed at 120 — the inner `Withdraw` wrote the field, then the
/// *outer* frame wrote its own stale copy back over it.
///
/// Cause: every frame got a copy of the fields in its scope and wrote
/// **all** of them back on exit. The last frame to exit won.
/// Fix: only the outermost frame for that object writes back
/// (`Interp::class_frames`).
#[test]
fn bug59_a_method_calling_a_sibling_keeps_the_write() {
    let cls = r#"
VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "clsT"

Option Explicit

Private mN As Double

Public Property Get N() As Double
    N = mN
End Property

Public Sub Bump(amount As Double)
    mN = mN + amount
End Sub

Public Function TryBump(amount As Double) As Boolean
    Bump amount
    TryBump = True
End Function
"#;
    let drv = r#"
Option Explicit

Sub Main()
    Dim t As Object
    Set t = New clsT
    t.Bump 5
    Debug.Print "direct=" & t.N
    Debug.Print "ok=" & t.TryBump(10)
    Debug.Print "after=" & t.N
End Sub
"#;
    let mut i = Interp::new();
    i.load(cls).expect("load class");
    i.load(drv).expect("load driver");
    i.call("Main", &[]).expect("call Main");
    let lines = i.output.borrow().lines.clone();

    assert_eq!(lines[0], "direct=5");
    assert_eq!(lines[1], "ok=True");
    assert_eq!(
        lines[2], "after=15",
        "the sibling call must be visible: 5 + 10 = 15, not 5"
    );
}

/// The outermost frame must still persist fields — the fix must not make
/// every class method forget its own writes.
#[test]
fn bug59_class_fields_still_persist_between_calls() {
    let cls = r#"
VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "clsS"

Option Explicit

Private mTotal As Long

Public Sub AddOnce()
    mTotal = mTotal + 1
End Sub

Public Property Get Total() As Long
    Total = mTotal
End Property
"#;
    let drv = r#"
Sub Main()
    Dim s As Object
    Set s = New clsS
    s.AddOnce
    s.AddOnce
    s.AddOnce
    Debug.Print s.Total
    Debug.Print TypeName(s)
End Sub
"#;
    let mut i = Interp::new();
    i.load(cls).expect("load class");
    i.load(drv).expect("load driver");
    i.call("Main", &[]).expect("Main");
    let lines = i.output.borrow().lines.clone();
    assert_eq!(lines[0], "3", "three separate calls accumulate");
    assert_eq!(lines[1], "clsS", "TypeName is the class name");
}

// ── BUG 60: `d.Item(k) = v` was a silent no-op ──────────────────────

/// `d.Item(key) = value` on a Dictionary wrote a **property called
/// `Item`** instead of the value under the key, so `d(key)` stayed
/// unchanged. No error, no warning.
///
/// Cause: the parser's `member_parts` dropped the call arguments, turning
/// `d.Item("Key") = 9` into `MemberAssign { member: "Item" }`.
#[test]
fn bug60_dictionary_item_assign_writes_the_key() {
    let out = run(r#"
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "Key", 1
    d.Item("Key") = 9
    Debug.Print d("Key")
    Debug.Print d.Count
End Sub
"#);
    assert_eq!(
        out,
        vec!["9", "1"],
        "Item(key) = v must overwrite the value"
    );
}

/// `Set d.Item(k) = obj` follows the same path.
#[test]
fn bug60_dictionary_set_item_assign_writes_the_key() {
    let out = run(r#"
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "Key", 1
    Set d.Item("Key") = 7
    Debug.Print d("Key")
End Sub
"#);
    assert_eq!(out, vec!["7"]);
}

/// Writing to a key that does not exist **adds** it (Excel behaviour).
#[test]
fn bug60_dictionary_item_assign_adds_a_missing_key() {
    let out = run(r#"
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    Debug.Print d.Count
    d.Item("new") = 5
    Debug.Print d.Count
    Debug.Print d("new")
    Debug.Print d.Exists("new")
End Sub
"#);
    assert_eq!(out, vec!["0", "1", "5", "True"]);
}

// ── BUG 61: `.Add` on an existing key had no error number ───────────

/// Excel raises **Err 457** (*"This key is already associated with an
/// element of this collection"*). The emulator raised a message with no
/// number, so `Err.Number` was 0 and `On Error` could not tell it apart.
#[test]
fn bug61_dictionary_add_existing_key_is_err_457() {
    let out = run(r#"
Sub Main()
    On Error Resume Next
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "Key", 1
    Err.Clear
    d.Add "Key", 2
    Debug.Print Err.Number
End Sub
"#);
    assert_eq!(out, vec!["457"]);
}

// ── BUG 62: the Date serial for 1900-01-01 ──────────────────────────

/// The OLE epoch is **1899-12-30**, so `1900-01-01` is serial **2**.
///
/// Microsoft, `Date data type`: *"Negative whole numbers represent dates
/// before 30 December 1899."* Excel instead starts at
/// `1900-01-01 = 1` and inserts a phantom `1900-02-29` for Lotus 1-2-3
/// compatibility.
///
/// This test pins the **emulator's** documented values so the docs and the
/// binary cannot drift apart. It is not an Excel-equality claim.
#[test]
fn bug62_date_serials_before_1900_03_01() {
    let out = run(r#"
Sub Main()
    Debug.Print CLng(DateSerial(1899, 12, 30))
    Debug.Print CLng(DateSerial(1900, 1, 1))
    Debug.Print CLng(DateSerial(1900, 2, 28))
    Debug.Print CLng(DateSerial(1900, 3, 1))
    Debug.Print IsDate("1900-02-29")
End Sub
"#);
    assert_eq!(
        out,
        vec![
            "0",     // the OLE epoch
            "2",     // Excel says 1
            "60",    // Excel also says 60
            "61",    // Excel also says 61
            "False", // 1900 was not a leap year
        ],
        "emulator serials, documented in examples/date-report.md"
    );
}

// ══════════════════════════════════════════════════════════════════════
// BUG 63: `Single` had no observable effect at all
//
// `Dim s As Single` parsed and ran, but Excel's whole point of the type —
// 32-bit storage — was ignored: `TypeName` said `"Double"` and the value
// kept full `f64` precision, so `s = 0.1 : s * 3` was
// `0.30000000000000004` instead of the `0.3` Excel shows.
//
// The fix is the *minimal* one: no `Single(f32)` variant in `VbaValue`
// (that would need ~16 new match arms and 16 catch-alls reviewed by hand),
// only
//   1. rounding to `f32` on assignment to a `Single`-declared name,
//   2. `TypeName`/`VarType` answered from the DECLARED type,
//   3. `Debug.Print s` formatted with 7 significant digits.
// ══════════════════════════════════════════════════════════════════════

/// A `Single` variable stores only `f32` precision — the storage size is
/// the whole reason the type exists.
#[test]
fn bug63_single_holds_f32_precision() {
    let out = run(r#"
Sub Main()
    Dim s As Single
    Dim d As Double
    s = 0.1
    d = 0.1
    ' `Single` cannot represent 0.1 exactly; `Double` has a different error.
    Debug.Print s = d
    Debug.Print s
    Debug.Print d
End Sub
"#);
    assert_eq!(
        out[0], "False",
        "f32(0.1) != f64(0.1) — the stored values really differ"
    );
    assert_eq!(out[1], "0.1", "a Single prints as 0.1, not f64 noise");
}

/// `TypeName` and `VarType` answer from the **declared** type, as Excel does.
#[test]
fn bug63_typename_and_vartype_report_single() {
    let out = run(r#"
Sub Main()
    Dim s As Single
    Dim d As Double
    Dim v
    s = 1.5
    d = 1.5
    v = 1.5
    Debug.Print TypeName(s)
    Debug.Print TypeName(d)
    Debug.Print TypeName(v)
    Debug.Print VarType(s)
    Debug.Print VarType(d)
    Debug.Print vbSingle
End Sub
"#);
    assert_eq!(
        out,
        vec!["Single", "Double", "Double", "4", "5", "4"],
        "declared Single -> \"Single\" / 4; Double and Variant unchanged"
    );
}

/// `Debug.Print s` uses 7 significant digits — VBA's `Single` display.
#[test]
fn bug63_single_prints_with_seven_significant_digits() {
    let out = run(r#"
Sub Main()
    Dim s As Single
    s = 0.1
    Debug.Print s
    s = 1.1
    Debug.Print s
    s = 0.3333333
    Debug.Print s
    s = 2
    Debug.Print s
    Debug.Print "cat=" & s
End Sub
"#);
    assert_eq!(
        out,
        vec!["0.1", "1.1", "0.3333333", "2", "cat=2"],
        "no f64 tail, and a whole number prints without a decimal point"
    );
}

/// An **expression** keeps `Double`: `TypeName(s * 2)` is `"Double"`,
/// because `Single * Integer` promotes in VBA too.
///
/// This is also why the fix is safe: it changes nothing for expressions,
/// only for a bare declared name.
#[test]
fn bug63_expressions_are_still_double() {
    let out = run(r#"
Sub Main()
    Dim s As Single
    s = 1.5
    Debug.Print TypeName(s * 2)
    Debug.Print TypeName(CSng(1.5))
    Debug.Print TypeName(1.5)
End Sub
"#);
    assert_eq!(
        out,
        vec!["Double", "Double", "Double"],
        "only a bare Single *variable* reports Single — `CSng` is documented \
         as Double (math/csng.md)"
    );
}

/// `&` concatenation uses the same 7-digit formatting as `Debug.Print`.
///
/// This is the form real code uses (`"a=" & s`), and without it the
/// `f64` tail leaked into the output.
#[test]
fn bug63_concat_of_single_uses_seven_digits() {
    let out = run(r#"
Sub Main()
    Dim s As Single
    s = 0.1
    Debug.Print "a=" & s
    s = 1.1
    Debug.Print "b=" & s
    Debug.Print "c=" & (s + 0)
End Sub
"#);
    assert_eq!(
        out[0], "a=0.1",
        "`&` with a Single must print 0.1, not 0.10000000149011612"
    );
    assert_eq!(out[1], "b=1.1");
    assert_eq!(
        out[2], "c=1.100000023841858",
        "an EXPRESSION keeps f64 - same as Excel's Double result"
    );
}

/// `Dim q!` — the `!` type character — is **NOT** supported: the lexer has
/// no `!` token, so the suffix is silently dropped and the variable is an
/// untyped Variant.
///
/// Documented so nobody writes `Dim q!` expecting a `Single`.
#[test]
fn bug63_type_character_bang_is_not_supported() {
    let out = run(r#"
Sub Main()
    Dim q!
    q = 1.5
    Debug.Print TypeName(q)
End Sub
"#);
    assert_eq!(
        out,
        vec!["Double"],
        "`!` is dropped by the lexer - a documented gap, not a Single"
    );
}

// ── Objects: the Dictionary/Collection facts used in 06-objects.md ────

/// A **read** of a missing Dictionary key returns `Empty` and does NOT
/// create it. Excel would have added the key.
///
/// Documented in `06-objects.md` as a difference from Excel.
#[test]
fn bug64_dictionary_read_of_missing_key_does_not_create_it() {
    let out = run(r#"
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    Debug.Print "before=" & d.Count
    Dim v As Variant
    v = d.Item("nope")
    Debug.Print "after=" & d.Count
    Debug.Print "exists=" & d.Exists("nope")
End Sub
"#);
    assert_eq!(out, vec!["before=0", "after=0", "exists=False"]);
}

/// A **write** of a missing Dictionary key DOES create it, as in Excel.
///
/// The two directions differ, so `06-objects.md` documents them separately.
#[test]
fn bug65_dictionary_write_of_missing_key_creates_it() {
    let out = run(r#"
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Item("n") = d.Item("n") + 1
    Debug.Print "val=" & d.Item("n")
    Debug.Print "count=" & d.Count
End Sub
"#);
    assert_eq!(out, vec!["val=1", "count=1"]);
}

/// `Dictionary.Remove` on a missing key raises `Err 1`.
/// Excel treats it as a no-op — a real difference, documented.
#[test]
fn bug66_dictionary_remove_missing_key_raises_err1() {
    let out = run(r#"
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    Err.Clear
    d.Remove "zz"
    Debug.Print "remove_err=" & Err.Number
End Sub
"#);
    assert_eq!(out, vec!["remove_err=1"]);
}

/// `Dictionary.Keys` is a **0-based** array.
#[test]
fn bug67_dictionary_keys_is_zero_based() {
    let out = run(r#"
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "a", 1
    d.Add "b", 2
    Dim ks As Variant
    ks = d.Keys
    Debug.Print "lbound=" & LBound(ks) & " ubound=" & UBound(ks)
    Debug.Print "k0=" & ks(0)
End Sub
"#);
    assert_eq!(out, vec!["lbound=0 ubound=1", "k0=a"]);
}

/// `CompareMode = TextCompare` is accepted but IGNORED — lookup stays
/// binary, so `Exists("A")` is `False` after adding `"a"`.
#[test]
fn bug68_dictionary_comparemode_is_ignored() {
    let out = run(r#"
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    Err.Clear
    d.CompareMode = 1
    Debug.Print "cmp_err=" & Err.Number
    d.Add "a", 1
    Debug.Print "lower=" & d.Exists("A")
    Debug.Print "exact=" & d.Exists("a")
End Sub
"#);
    assert_eq!(
        out,
        vec!["cmp_err=0", "lower=False", "exact=True"],
        "CompareMode must not change lookup - always binary"
    );
}

/// `Dim d As New Dictionary` does NOT work — it fails on first use.
///
/// `06-objects.md` tells readers to always use `CreateObject`.
#[test]
fn bug69_dim_as_new_dictionary_does_not_work() {
    let mut i = Interp::new();
    i.load(
        r#"
Sub Main()
    Dim d As New Dictionary
    d.Add "x", 1
End Sub
"#,
    )
    .expect("load");
    assert!(
        i.call("Main", &[]).is_err(),
        "`Dim d As New Dictionary` must fail - use CreateObject instead"
    );
}

/// `Collection.Item` out of range raises `Err 1`, not Excel's `Err 9`.
#[test]
fn bug70_collection_out_of_range_is_err1() {
    let out = run(r#"
Sub Main()
    Dim c As Collection
    Set c = New Collection
    c.Add "a"
    On Error Resume Next
    Err.Clear
    Dim x As Variant
    x = c.Item(9)
    Debug.Print "oor_err=" & Err.Number
End Sub
"#);
    assert_eq!(out, vec!["oor_err=1"]);
}

/// An unset object raises `Err 1`, not Excel's `Err 91`.
#[test]
fn bug71_unset_object_is_err1() {
    let out = run(r#"
Sub Main()
    Dim c As Collection
    On Error Resume Next
    Err.Clear
    c.Add 1
    Debug.Print "unset_err=" & Err.Number
End Sub
"#);
    assert_eq!(out, vec!["unset_err=1"]);
}

/// `TypeName` of a Collection / Dictionary is `"Object"`, not their name.
/// `VarType` is `9` and `IsObject` is `True` — those are the reliable tests.
#[test]
fn bug72_collection_and_dictionary_typename_is_object() {
    let out = run(r#"
Sub Main()
    Dim c As Collection
    Dim d As Object
    Set c = New Collection
    Set d = CreateObject("Scripting.Dictionary")
    Debug.Print "coll=" & TypeName(c) & "/" & VarType(c) & "/" & IsObject(c)
    Debug.Print "dict=" & TypeName(d) & "/" & VarType(d) & "/" & IsObject(d)
End Sub
"#);
    assert_eq!(
        out,
        vec!["coll=Object/9/True", "dict=Object/9/True"],
        "TypeName is 'Object' for both - do not branch on it"
    );
}

/// `IsObject(Nothing)` is `True`, and `x Is Nothing` is the identity test.
#[test]
fn bug73_nothing_identity() {
    let out = run(r#"
Sub Main()
    Dim c As Collection
    Set c = New Collection
    Debug.Print "unset=" & (c Is Nothing)
    Set c = Nothing
    Debug.Print "after=" & (c Is Nothing)
    Debug.Print "isobj=" & IsObject(Nothing)
End Sub
"#);
    assert_eq!(out, vec!["unset=False", "after=True", "isobj=True"]);
}

// ==========================================================================
// BUGS 74+ — found while running a real accounting project (T212 export).
//
// Source of every report: `Investicii/T212/docs/emulator-bugs/README.md`.
// Each test is the minimal repro from that file, with the value **Excel**
// gives in the assertion. If the emulator and Excel ever disagree, this
// test must fail — that is its whole purpose.
// ==========================================================================

/// **B04** — `ByRef` on a `Variant` parameter did not reach the caller.
///
/// Excel: the argument is a reference; `b = n` changes the caller's variable.
/// Emulator 1.0.1: silent `qty=0` — no error at all, which is the worst
/// class of bug for an accounting report.
#[test]
fn bug74_byref_variant_reaches_the_caller() {
    let out = run(r#"
Sub Main()
    Dim book As Variant
    book = Empty
    AddLot book, 10
    Debug.Print "qty="; Qty(book)
    Call AddLotFunc(book, 10)
    Debug.Print "qty after Function form="; Qty(book)
End Sub

Private Sub AddLot(ByRef b As Variant, ByVal n As Double)
    b = n
End Sub

Private Function AddLotFunc(ByRef b As Variant, ByVal n As Double) As Boolean
    b = n
    AddLotFunc = True
End Function

Private Function Qty(ByVal b As Variant) As Double
    Qty = 0
    If IsEmpty(b) Then Exit Function
    Qty = b
End Function
"#);
    assert_eq!(
        out,
        vec!["qty=10", "qty after Function form=10"],
        "ByRef Variant must write back (Excel semantics)"
    );
}

/// `ByVal` must **not** write back — the counterpart of bug74.
#[test]
fn bug74_byval_does_not_write_back() {
    let out = run(r#"
Sub Main()
    Dim n As Long
    n = 1
    Bump n
    Debug.Print "after ByVal="; n
End Sub

Private Sub Bump(ByVal x As Long)
    x = x + 100
End Sub
"#);
    assert_eq!(out, vec!["after ByVal=1"]);
}

/// `ByRef` on an **array element** writes back (`AddOne a(2)`) — a separate
/// path from the variable slot.
#[test]
fn bug74_byref_array_element_writes_back() {
    let out = run(r#"
Sub Main()
    Dim a(1 To 3) As Long
    a(2) = 10
    AddOne a(2)
    Debug.Print "a(2)="; a(2)
End Sub

Private Sub AddOne(ByRef x As Long)
    x = x + 1
End Sub
"#);
    assert_eq!(out, vec!["a(2)=11"]);
}

/// `ByRef` on a **class field** (`AddOne c.Total`) writes back through the
/// `Property Let` when the class defines one.
#[test]
fn bug74_byref_class_field_writes_back() {
    let mut i = Interp::new();
    i.load(
        r#"VERSION 1.0 CLASS
Attribute VB_Name = "Counter"
Private mTotal As Long
Public Property Get Total() As Long
    Total = mTotal
End Property
Public Property Let Total(ByVal v As Long)
    mTotal = v
End Property
"#,
    )
    .expect("load class");
    i.load(
        r#"Sub Main()
    Dim c As Object
    Set c = New Counter
    AddOne c.Total
    Debug.Print "total="; c.Total
End Sub

Private Sub AddOne(ByRef x As Long)
    x = x + 1
End Sub
"#,
    )
    .expect("load driver");
    i.call("Main", &[]).expect("call");
    assert_eq!(i.output.borrow().lines, vec!["total=1"]);
}

/// **B01** — `ReDim` on a `ByRef` parameter is lost: the array "disappears".
///
/// Excel: `ReDim v(5)` inside a `Sub` resizes the caller's Variant.
/// Emulator 1.0.1: `IsArray(one)` was `False` — the whole FIFO book was empty.
#[test]
fn bug75_redim_in_sub_reaches_the_caller() {
    let out = run(r#"
Sub Main()
    Dim one As Variant
    Fill1D one
    Debug.Print "IsArray="; IsArray(one)
    If IsArray(one) Then Debug.Print "ub="; UBound(one)
    Debug.Print "v0="; one(0)
End Sub

Private Sub Fill1D(ByRef v As Variant)
    ReDim v(5)
    v(0) = "a"
End Sub
"#);
    assert_eq!(out, vec!["IsArray=True", "ub=5", "v0=a"]);
}

/// **B01** (2D) — `ReDim t(3, 1)` inside a `Sub`, read in `Main` = 4x2.
#[test]
fn bug75_redim_2d_in_sub_reaches_the_caller() {
    let out = run(r#"
Sub Main()
    Dim b As Variant
    Fill2D b
    Debug.Print "IsArray="; IsArray(b)
    Debug.Print "UBound1="; UBound(b, 1)
    Debug.Print "b(0,1)="; b(0, 1)
End Sub

Private Sub Fill2D(ByRef t As Variant)
    ReDim t(3, 1)
    t(0, 0) = 1
    t(0, 1) = 1.17
End Sub
"#);
    assert_eq!(out, vec!["IsArray=True", "UBound1=3", "b(0,1)=1.17"]);
}

/// **B01** (bare call) — `Fill rates` (no parentheses) was misparsed as
/// `Fill` + a procedure named `rates` → `unknown procedure: rates`.
#[test]
fn bug75_bare_call_with_variant_argument() {
    let out = run(r#"
Sub Main()
    Dim rates As Variant
    Fill rates
    Debug.Print "rates(0,1)="; rates(0, 1)
End Sub

Private Sub Fill(ByRef r As Variant)
    ReDim r(3, 1)
    r(0, 0) = 1
    r(0, 1) = 1.17
End Sub
"#);
    assert_eq!(out, vec!["rates(0,1)=1.17"]);
}

/// **B02** — `Set x = New <Class>` works for a user class, not only for
/// `Collection`/`Dictionary`.
#[test]
fn bug76_set_new_user_class() {
    let mut i = Interp::new();
    i.load(
        r#"VERSION 1.0 CLASS
Attribute VB_Name = "CostBook"
Private mQty As Double
Public Sub Lot(ByVal qty As Double)
    mQty = mQty + qty
End Sub
Public Function Qty() As Double
    Qty = mQty
End Function
"#,
    )
    .expect("load class");
    i.load(
        r#"Sub Main()
    Dim b As Object
    Set b = New CostBook
    b.Lot 10
    Debug.Print "qty="; b.Qty
    Debug.Print "type="; TypeName(b)
End Sub
"#,
    )
    .expect("load driver");
    i.call("Main", &[]).expect("call");
    assert_eq!(i.output.borrow().lines, vec!["qty=10", "type=CostBook"]);
}

/// **B03** — `Dim x As New <Class>` is a **lazy** declaration: the object is
/// created on first use, and `x.Method` works.
#[test]
fn bug77_dim_as_new_is_lazy_and_usable() {
    let mut i = Interp::new();
    i.load(
        r#"VERSION 1.0 CLASS
Attribute VB_Name = "CostBook"
Private mQty As Double
Public Sub Lot(ByVal qty As Double)
    mQty = mQty + qty
End Sub
Public Function Qty() As Double
    Qty = mQty
End Function
"#,
    )
    .expect("load class");
    i.load(
        r#"Sub Main()
    Dim c As New CostBook
    c.Lot 5
    Debug.Print "qty="; c.Qty
End Sub
"#,
    )
    .expect("load driver");
    i.call("Main", &[]).expect("call");
    assert_eq!(i.output.borrow().lines, vec!["qty=5"]);
}

/// **B03** (second half) — a class method may call a **module-level function**.
/// In Excel the project is one unit; before this fix the class could only see
/// its own methods, so business logic and helpers had to live separately.
#[test]
fn bug77_class_method_calls_module_function() {
    let mut i = Interp::new();
    i.load(
        r#"Attribute VB_Name = "modFx"
Public Function Fx_RateOn(ByVal ccy As String) As Double
    If ccy = "EUR" Then
        Fx_RateOn = 2
    Else
        Fx_RateOn = 1
    End If
End Function
"#,
    )
    .expect("load module");
    i.load(
        r#"VERSION 1.0 CLASS
Attribute VB_Name = "CostBook"
Private mCost As Double
Public Sub Lot(ByVal cost As Double)
    mCost = mCost + cost * Fx_RateOn("EUR")
End Sub
Public Function TotalCost() As Double
    TotalCost = mCost
End Function
"#,
    )
    .expect("load class");
    i.load(
        r#"Sub Main()
    Dim b As Object
    Set b = New CostBook
    b.Lot 100
    Debug.Print "cost="; b.TotalCost
End Sub
"#,
    )
    .expect("load driver");
    i.call("Main", &[]).expect("call");
    assert_eq!(i.output.borrow().lines, vec!["cost=200"]);
}

/// **B05** — `Input$(n, #f)` exists (canonical read of a whole CSV).
#[test]
fn bug78_input_dollar_reads_the_whole_file() {
    let dir = std::env::temp_dir().join("vba_emu_bug78");
    let _ = std::fs::create_dir_all(&dir);
    let mut i = Interp::with_sandbox(&dir);
    i.load(
        r#"Sub Main()
    Dim f As Integer
    Dim txt As String
    f = FreeFile
    Open "bug78.txt" For Output As #f
    Print #f, "a,b,c"
    Close #f
    f = FreeFile
    Open "bug78.txt" For Input As #f
    txt = Input$(LOF(f), f)
    Close #f
    Debug.Print "len="; Len(txt)
    Debug.Print "head="; Left$(txt, 3)
End Sub
"#,
    )
    .expect("load");
    i.call("Main", &[]).expect("call");
    // `Print #f, "a,b,c"` writes `a,b,c\r\n` = 7 bytes — measured in Excel.
    assert_eq!(i.output.borrow().lines, vec!["len=7", "head=a,b"]);
}

/// `Input$(0, #f)` is `""`, not an error (Excel does not raise here).
#[test]
fn bug78_input_dollar_zero_is_empty_string() {
    let dir = std::env::temp_dir().join("vba_emu_bug78b");
    let _ = std::fs::create_dir_all(&dir);
    let mut i = Interp::with_sandbox(&dir);
    i.load(
        r#"Sub Main()
    Dim f As Integer
    f = FreeFile
    Open "b78.txt" For Output As #f
    Print #f, "abc"
    Close #f
    f = FreeFile
    Open "b78.txt" For Input As #f
    Debug.Print "empty=["; Input$(0, f); "]"
    Close #f
End Sub
"#,
    )
    .expect("load");
    i.call("Main", &[]).expect("call");
    assert_eq!(i.output.borrow().lines, vec!["empty=[]"]);
}

/// **B06** — duplicate procedure names are a **compile error**
/// (`Ambiguous name detected`), not "the last one wins".
#[test]
fn bug79_duplicate_procedure_is_an_error() {
    let mut i = Interp::new();
    let err = i
        .load(
            r#"Sub Main()
End Sub
Public Function Total() As String
    Total = "first"
End Function
Public Function Total() As String
    Total = "second"
End Function
"#,
        )
        .expect_err("duplicate procedure must be refused");
    assert!(
        err.to_string().contains("Ambiguous name detected"),
        "error must name the Excel message, got: {}",
        err
    );
}

/// **B07** — `Debug.Print` lines survive a later runtime error.
///
/// The CLI prints `interp.output` unconditionally (`src/main.rs`); this test
/// asserts the **interpreter** keeps them.
#[test]
fn bug80_debug_print_survives_a_later_error() {
    let mut i = Interp::new();
    i.load(
        r#"Sub Main()
    Debug.Print "line 1"
    Debug.Print "line 2"
    Dim z As Double
    Dim one As Double
    one = 1
    z = one / z
    Debug.Print "never"
End Sub
"#,
    )
    .expect("load");
    let err = i.call("Main", &[]).expect_err("division by zero");
    assert!(err.to_string().contains("division"), "got: {}", err);
    assert_eq!(
        i.output.borrow().lines,
        vec!["line 1", "line 2"],
        "output printed before the error must be kept"
    );
}

/// **B10** — `load_project` splits a concatenated project by `Attribute VB_Name`
/// and keeps a `VERSION 1.0 CLASS` module **a class**.
#[test]
fn bug81_project_of_several_modules() {
    let mut i = Interp::new();
    let project = r#"Attribute VB_Name = "modFx"
Public Function Rate() As Double
    Rate = 2
End Function
VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CostBook"
Private mQty As Double
Public Sub Lot(ByVal qty As Double)
    mQty = mQty + qty * Rate()
End Sub
Public Function Total() As Double
    Total = mQty
End Function
Attribute VB_Name = "main"
Sub Main()
    Dim b As Object
    Set b = New CostBook
    b.Lot 10
    Debug.Print "total="; b.Total
End Sub
"#;
    i.load_project(project).expect("load project");
    i.call("Main", &[]).expect("call");
    assert_eq!(i.output.borrow().lines, vec!["total=20"]);
}

/// A single module without `Attribute VB_Name` still loads as one module
/// (`load_project` must not break plain test files).
#[test]
fn bug81_single_module_without_attribute() {
    let mut i = Interp::new();
    i.load_project("Sub Main()\n    Debug.Print \"ok\"\nEnd Sub\n")
        .expect("load");
    i.call("Main", &[]).expect("call");
    assert_eq!(i.output.borrow().lines, vec!["ok"]);
}

/// `split_modules`: the two boundaries are `VERSION 1.0 CLASS` and
/// `Attribute VB_Name`, and the class `VB_Name` belongs to the class segment.
#[test]
fn bug81_split_modules_boundaries() {
    let src = "Attribute VB_Name = \"A\"\nSub P()\nEnd Sub\nVERSION 1.0 CLASS\nBEGIN\nEND\nAttribute VB_Name = \"C\"\nSub Q()\nEnd Sub\nAttribute VB_Name = \"B\"\nSub R()\nEnd Sub\n";
    let segs = vba_emulator::interp::split_modules(src);
    assert_eq!(segs.len(), 3, "got: {:#?}", segs);
    assert!(segs[0].contains("Sub P"));
    assert!(segs[1].starts_with("VERSION"), "got: {:?}", segs[1]);
    assert!(segs[1].contains("\"C\""));
    assert!(segs[2].contains("Sub R"));
}

/// `Dim q!` — the lexer has no `!` token, so the suffix is **lost**. This is
/// a known gap (documented in `HANDOVER.md`), asserted so it cannot regress
/// silently into something worse.
#[test]
fn bug82_dim_bang_suffix_is_a_known_gap() {
    let out = run(r#"
Sub Main()
    Dim q!
    q = 1.5
    Debug.Print TypeName(q)
End Sub
"#);
    assert_eq!(out, vec!["Double"], "known gap: `!` suffix is not Single");
}

// ==========================================================================
// v1.0.3 — the open bugs from the same accounting project after 1.0.2
// ==========================================================================

/// **B13** — `Property Get X` + `Property Let X` is **one** property with two
/// accessors, not a duplicate. Before, every read/write property was rejected
/// as `Ambiguous name detected` (and lint reported L12).
#[test]
fn bug83_property_get_and_let_share_one_name() {
    let out = run(r#"
Public Property Get Total() As Double
    Total = 1
End Property

Public Property Let Total(ByVal v As Double)
End Property

Sub Main()
    Debug.Print "Total="; Total
End Sub
"#);
    assert_eq!(
        out,
        vec!["Total=1"],
        "Get+Let is one property, not a duplicate"
    );
}

/// Two `Sub`s with the same name are still a compile error (the real reason
/// L12 exists) — the B13 fix must not weaken that.
#[test]
fn bug83_two_subs_with_the_same_name_are_still_an_error() {
    let mut i = Interp::new();
    let err = i
        .load(
            r#"Sub Main()
End Sub
Sub DoIt()
End Sub
Sub DoIt()
End Sub
"#,
        )
        .expect_err("two Subs with one name must be refused");
    assert!(
        err.to_string().contains("Ambiguous name detected"),
        "{}",
        err
    );
}

/// **B16** — a module-level variable written through a call that goes
/// **through another module** must keep its value (Excel: `pass=2`).
///
/// This was the dangerous one: the write was silently dropped, so a test
/// harness aggregating from another module reported `0 PASS, 0 FAIL` with
/// exit `0` — a green suite that tested nothing.
#[test]
fn bug84_module_state_survives_a_call_through_another_module() {
    let mut i = Interp::new();
    // H — owns the state.
    i.load(
        r#"Attribute VB_Name = "Harness"
Private mPass As Long
Public Sub Reset()
    mPass = 0
End Sub
Public Sub Bump()
    mPass = mPass + 1
End Sub
Public Function GetPass() As Long
    GetPass = mPass
End Function
"#,
    )
    .expect("load harness");
    // M — a middle module that calls the owner on behalf of someone else.
    i.load(
        r#"Attribute VB_Name = "Middle"
Public Sub DoBump()
    Bump
End Sub
"#,
    )
    .expect("load middle");
    // X — the caller.
    i.load(
        r#"Attribute VB_Name = "Caller"
Public Sub Run()
    Reset
    Bump
    DoBump
    Debug.Print "pass=" & GetPass()
End Sub
"#,
    )
    .expect("load caller");
    i.call("Run", &[]).expect("call");
    assert_eq!(
        i.output.borrow().lines,
        vec!["pass=2"],
        "the call through `Middle` must reach `Harness`'s state"
    );
}

/// A bare `Sub` name on its own line, defined in **another module**, is a call
/// (Excel semantics). Before, it was read as a variable and silently did
/// nothing — this is the root of bug84.
#[test]
fn bug84_bare_sub_name_from_another_module_is_a_call() {
    let mut i = Interp::new();
    i.load(
        r#"Attribute VB_Name = "Lib"
Public Function Hits() As Long
    Hits = mHits
End Function
Private mHits As Long
Public Sub Hit()
    mHits = mHits + 1
End Sub
"#,
    )
    .expect("load lib");
    i.load(
        r#"Attribute VB_Name = "Driver"
Public Sub Run()
    Hit
    Hit
    Debug.Print "hits=" & Hits()
End Sub
"#,
    )
    .expect("load driver");
    i.call("Run", &[]).expect("call");
    assert_eq!(i.output.borrow().lines, vec!["hits=2"]);
}

/// **B14** — `--project <dir> <Procedure>` runs that procedure.
///
/// The CLI is exercised through `parse_args` indirectly: the public entry is
/// `main`, so this test drives the binary the same way a user would.
#[test]
fn bug85_project_mode_accepts_a_procedure_name() {
    let dir = std::env::temp_dir().join("vba_emu_bug85");
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(&dir).expect("mkdir");
    std::fs::write(
        dir.join("mod.bas"),
        "Attribute VB_Name = \"mod\"\nSub Main()\n    Debug.Print \"Main runs\"\nEnd Sub\nPublic Sub Report()\n    Debug.Print \"Report runs\"\nEnd Sub\n",
    )
    .expect("write");

    let bin = env!("CARGO_BIN_EXE_vba-emulator");
    let out = std::process::Command::new(bin)
        .arg("--project")
        .arg(&dir)
        .arg("Report")
        .output()
        .expect("run");
    let stdout = String::from_utf8_lossy(&out.stdout);
    assert!(
        out.status.success(),
        "expected success, got {:?} / {}",
        out.status,
        String::from_utf8_lossy(&out.stderr)
    );
    assert!(
        stdout.contains("Report runs"),
        "`--project dir Report` must run `Report`, got: {stdout}"
    );
}

// ==========================================================================
// v1.0.4 — Format() with a date format on a NUMBER
//
// Measured in real Excel 16.0 (`.tmp/excel-probe/`): Excel formats a number
// with a date format as a DATE. The emulator returned the number itself.
// ==========================================================================

/// `Format(45366, "yyyy-mm-dd")` is a date in Excel, not `"45366"`.
///
/// The row is a `Double`/`Long` holding an OLE serial — common when a date
/// comes from a cell or `CDbl()`. Excel then formats it as a date.
#[test]
fn bug86_format_number_with_date_format() {
    let out = run(r#"
Sub Main()
    Dim d As Date
    d = DateSerial(2024, 3, 15)
    Debug.Print "1="; Format$(CDbl(d), "yyyy-mm-dd")
    Debug.Print "2="; Format$(45366, "yyyy-mm-dd")
    Debug.Print "3="; Format$(45366&, "dd/mm/yyyy")
End Sub
"#);
    assert_eq!(
        out,
        vec!["1=2024-03-15", "2=2024-03-15", "3=15/03/2024"],
        "Excel formats a number with a date format as a date"
    );
}

/// Single-letter tokens are valid date formats too: `Format(45366, "d")` is
/// `"15"` and `Format(45366, "mm")` is `"03"` in Excel.
#[test]
fn bug86_single_letter_date_tokens() {
    let out = run(r#"
Sub Main()
    Debug.Print "d=["; Format$(45366, "d"); "]"
    Debug.Print "m=["; Format$(45366, "m"); "]"
    Debug.Print "mm=["; Format$(45366, "mm"); "]"
    Debug.Print "yy=["; Format$(45366, "yy"); "]"
End Sub
"#);
    assert_eq!(out, vec!["d=[15]", "m=[3]", "mm=[03]", "yy=[24]"]);
}

/// The counter-case: **numeric** formats must stay numeric. `"Standard"`
/// contains a `d` and `"Currency"` contains `n` — treating every letter as a
/// date token produced `0ta018ar18` during development of bug86.
#[test]
fn bug86_numeric_named_formats_are_not_dates() {
    let out = run(r##"
Sub Main()
    Debug.Print "1="; Format$(1234.5, "Standard")
    Debug.Print "2="; Format$(1234.5, "Currency")
    Debug.Print "3="; Format$(1234.5, "#,##0.00")
    Debug.Print "4="; Format$(7, "000")
    Debug.Print "5="; Format$(0.25, "0%")
    Debug.Print "6="; Format$(5, "#")
End Sub
"##);
    assert_eq!(
        out,
        vec![
            "1=1,234.50",
            "2=$1,234.50",
            "3=1,234.50",
            "4=007",
            "5=25%",
            "6=5"
        ],
        "numeric formats must not be parsed as date tokens"
    );
}

/// A `Date`-typed value still formats the same way (no regression).
#[test]
fn bug86_date_typed_value_unchanged() {
    let out = run(r#"
Sub Main()
    Dim d As Date
    d = DateSerial(2024, 3, 15)
    Debug.Print Format$(d, "yyyy-mm-dd")
    Debug.Print Format$(d, "dddd")
    Debug.Print Format$(d, "d")
End Sub
"#);
    assert_eq!(out, vec!["2024-03-15", "Friday", "15"]);
}
