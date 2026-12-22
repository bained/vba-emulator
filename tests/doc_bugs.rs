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
