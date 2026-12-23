const fs = require("fs");
const path = require("path");

const ROOT = path.join(__dirname, "..", "docs", "ai");
const OUT = path.join(ROOT, "index.json");

// ---- page order, by topic ------------------------------------------------
const TOP = [
  ["README.md", "About this folder"],
  ["00-overview.md", "Overview (2 min)"],
  ["01-installation.md", "Installation"],
  ["02-cli.md", "CLI reference"],
  ["limits.md", "What does NOT work", "read first"],
  ["ai-workflow.md", "Working with AI"],
];

const GUIDES = [
  ["03-sandbox.md", "Sandbox — file access"],
  ["04-shell.md", "Shell — external programs"],
  ["05-lint.md", "Linter — L1 to L11"],
  ["06-objects.md", "Objects — Collection, Dictionary, classes"],
];

// group label, directory, and the human name for the "_all" entry
const GROUPS = [
  ["Math", "math", "All math functions"],
  ["Strings", "strings", "All string functions"],
  ["Dates", "dates", "All date functions"],
  ["Type checks", "typecheck", "All type checks"],
  ["Arrays", "arrays", "All array functions"],
  ["Files", "files", "All file functions"],
  ["Misc", "misc", "All misc functions"],
];

const CONSTANTS = [
  ["constants/_all.md", "All 127 constants"],
  ["constants/vb-enums.md", "VarType, compare, vbObjectError"],
  ["constants/vb-msgbox.md", "MsgBox styles and results"],
  ["constants/vb-files.md", "File attributes"],
  ["constants/vb-color.md", "Colours"],
  ["constants/vb-date.md", "Weekday constants"],
  ["constants/xl-enums.md", "xl* and ad* enums"],
];

const SYNTAX = [
  ["syntax/operators/_all.md", "Operators and precedence"],
  ["syntax/statements/_all.md", "Statements"],
  ["syntax/keywords/_all.md", "Keywords"],
];

const EXAMPLES = [
  ["examples/hello.md", "Hello world"],
  ["examples/csv-processing.md", "CSV processing"],
  ["examples/text-transform.md", "Text transforms"],
  ["examples/date-report.md", "Date report"],
  ["examples/dictionary-usage.md", "Dictionary"],
  ["examples/class-module.md", "Class module"],
  ["examples/array-sort.md", "Array sort"],
];

const MACHINES = [
  ["llms.txt", "llms.txt — the map", null, true],
  ["llms-full.txt", "llms-full.txt — everything", null, true],
  ["_FIXED.md", "Bugs fixed, with evidence"],
];

// A readable title from a filename: "filedatetime" -> "FileDateTime".
function title(name) {
  const base = name.replace(/\.md$/, "");
  // Explicit casing for the names that do not follow one rule.
  const FIX = {
    ucase: "UCase", lcase: "LCase", ascw: "AscW", chrw: "ChrW",
    cstr: "CStr", cbool: "CBool", cbyte: "CByte", cdbl: "CDbl",
    cint: "CInt", clng: "CLng", csng: "CSng", cdate: "CDate",
    instr: "InStr", instrrev: "InStrRev", strcomp: "StrComp",
    strreverse: "StrReverse", ltrim: "LTrim", rtrim: "RTrim",
    isarray: "IsArray", isdate: "IsDate", isempty: "IsEmpty",
    iserror: "IsError", ismissing: "IsMissing", isnull: "IsNull",
    isnumeric: "IsNumeric", isobject: "IsObject", typename: "TypeName",
    vartype: "VarType", iif: "IIf", lbound: "LBound", ubound: "UBound",
    filedatetime: "FileDateTime", filelen: "FileLen", freefile: "FreeFile",
    getattr: "GetAttr", doevents: "DoEvents", inputbox: "InputBox",
    msgbox: "MsgBox", shellwait: "ShellWait", dateadd: "DateAdd",
    datediff: "DateDiff", dateserial: "DateSerial", datevalue: "DateValue",
    monthname: "MonthName", timeserial: "TimeSerial", timevalue: "TimeValue",
    weekday: "Weekday", weekdayname: "WeekdayName", randomize: "Randomize",
  };
  return FIX[base] || (base.charAt(0).toUpperCase() + base.slice(1));
}

function page(p) {
  const entry = { path: "ai/" + p[0], title: p[1] };
  if (p[2]) entry.badge = p[2];
  if (p[3]) entry.raw = true;
  return entry;
}

// every individual .md inside a group directory, alphabetical, "_all" first
function groupPages(dir, allLabel) {
  const files = fs.readdirSync(path.join(ROOT, "builtins", dir))
    .filter(f => f.endsWith(".md"))
    .sort();
  const out = [];
  if (files.includes("_all.md")) {
    out.push({ path: "ai/builtins/" + dir + "/_all.md", title: allLabel });
  }
  files.filter(f => f !== "_all.md").forEach(f => {
    out.push({ path: "ai/builtins/" + dir + "/" + f, title: title(f) });
  });
  return out;
}

const sections = [
  { title: "Start here", pages: TOP.map(page) },
  { title: "Guides", pages: GUIDES.map(page) },
];

// One sidebar section per function group, with every function listed.
GROUPS.forEach(([label, dir, allLabel]) => {
  sections.push({ title: label, pages: groupPages(dir, allLabel) });
});

sections.push({ title: "Constants", pages: CONSTANTS.map(page) });
sections.push({ title: "Syntax", pages: SYNTAX.map(page) });
sections.push({ title: "Examples", pages: EXAMPLES.map(page) });
sections.push({ title: "For machines", pages: MACHINES.map(page) });

// ⚠️ Версията се ЧЕТЕ от Cargo.toml — не се пише на ръка.
//
// Преди тук имаше `version: "1.0.1"` твърдо зададено, значи `index.json` и
// надписът в `index.html` оставаха на старата версия след всеки релийз.
// Реалният резултат: сайтът показваше „1.0.1“, а всяка друга страница —
// 1.0.3. Едно място, което греши, е достатъчно, за да изглежда цялата
// документация остаряла.
const cargoToml = fs.readFileSync(path.join(ROOT, "..", "..", "Cargo.toml"), "utf8");
const versionMatch = cargoToml.match(/^version\s*=\s*"([^"]+)"/m);
if (!versionMatch) {
  console.error("cannot read version from Cargo.toml");
  process.exit(1);
}
const VERSION = versionMatch[1];

const json = { version: VERSION, sections: sections };

// sanity: every listed path must exist, and every .md on disk must be listed
let n = 0, bad = 0;
const listed = new Set();
sections.forEach(s => s.pages.forEach(p => {
  n++;
  listed.add(p.path);
  if (!fs.existsSync(path.join(ROOT, "..", p.path))) {
    console.log("MISSING ON DISK: " + p.path); bad++;
  }
}));

const walk = []; (function w(d) {
  for (const e of fs.readdirSync(d, { withFileTypes: true })) {
    const full = path.join(d, e.name);
    if (e.isDirectory()) { w(full); continue; }
    if (/\.(md|txt)$/.test(e.name)) {
      walk.push("ai/" + path.relative(ROOT, full).replace(/\\/g, "/"));
    }
  }
})(ROOT);
const unlisted = walk.filter(f => !listed.has(f));

fs.writeFileSync(OUT, JSON.stringify(json, null, 2) + "\n");
console.log("sections   : " + sections.length);
console.log("pages      : " + n);
console.log("on disk    : " + walk.length);
console.log("missing    : " + bad);
console.log("unlisted   : " + unlisted.length + (unlisted.length ? "\n  " + unlisted.join("\n  ") : ""));
