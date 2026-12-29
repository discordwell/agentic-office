// What a cell shows by its number format. The expected texts are those of Microsoft's public pages, "Number format codes", "Review guidelines for
// customizing a number format" and "Date systems in Excel", and of ISO/IEC 29500-1 18.8.30; "?" and "_x" leave spaces, which are written out.
import { expect, test } from "vitest";
import type { CellValue } from "@agentic-office/contracts";
import { generalText, renderNumber } from "./numfmt.ts";

type Row = readonly [code: string, value: number, shown: string];
const shown = (code: string, value: number | CellValue, date1904 = false): string => {
  const r = renderNumber(typeof value === "number" ? { kind: "number", n: value } : value, code, date1904);
  return "shown" in r ? r.shown : "not rendered";
};
/** The day's number, and a time as the part of a day that it is. */
const D = (y: number, m: number, d: number): number => (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86_400_000;
const t = (h: number, m: number, s: number): number => (h * 3600 + m * 60 + s) / 86_400;

const [SALES, SCALED] = ['[Blue]#,##0.00_);[Red](#,##0.00);0.00;"sales "@', '[<1000]0;[<1000000]0.0,"K";0.0,,"M"'];
const NUMBERS: readonly Row[] = [
  ["0", 1234.5, "1235"], ["0", -1234.5, "-1235"], ["0", 2.5, "3"], ["#", 0, ""], ["#.##", 0.631, ".63"], ["#.##", 12, "12."], ["0.0?", 8.9, "8.9 "], ["???.???", 2.8, "  2.8  "], ["0000", -42, "-0042"],
  ["0.00", -0.005, "-0.01"], ["#,##0", 999.5, "1,000"], ["#,##0.00", -1234567.891, "-1,234,567.89"], ["0,000", 5, "0,005"], ["0.00%", 0.12345, "12.35%"], ["0%", 2.8, "280%"],
  ["#,", 12000, "12"], ['0.0,,"M"', 12200000, "12.2M"], ["0,", 500, "1"],
  ["0.00E+00", 0.000123, "1.23E-04"], ["0.00E+00", 9.999, "1.00E+01"], ["##0.0E+0", 12345, "12.3E+3"], ["0.0E-0", 1234, "1.2E3"], ["0.00e+00", 12345, "1.23e+04"],
  ["# ?/?", 2.333, "2 1/3"], ["# ??/??", 1.25, "1  1/4 "], ["# ???/???", 5.3, "5   3/10 "], ["# ?/8", 3.5, "3 4/8"], ["?/?", 1.5, "3/2"],
  ["0;(0)", -5, "(5)"], ['0;-0;"-"', 0, "-"], ["+0;-0;0", 5, "+5"], [";;;", 5, ""], ['0;"minus "0', -8, "minus 8"], [SALES, 1234.5, "1,234.50 "], [SALES, -1234.5, "(1,234.50)"], [SALES, 0, "0.00"],
  ["$#,##0.00", -1234.5, "-$1,234.50"], ["(###) ###-####", 5551234567, "(555) 123-4567"], ['"000"#', 12, "00012"], ["0 \\m", 5, "5 m"], ["_(0_)", 5, " 5 "], ["#,##0.00 [$€-407]", 1234.5, "1,234.50 €"],
  ['[=1]"one";[=2]"two";0', 2, "two"], ['[=1]"one";[=2]"two";0', 3, "3"], [SCALED, 500, "500"], [SCALED, 5000, "5.0K"], [SCALED, 5000000, "5.0M"], ["[Red][<=100];[Blue][>100]", 100, "100"], ["@", 12, "12"],
];
const DAY = D(2026, 3, 5), LATER = D(2026, 11, 23);
const DAYS: readonly Row[] = [
  ["m mm mmm mmmm mmmmm", DAY, "3 03 Mar March M"], ["d dd ddd dddd", DAY, "5 05 Thu Thursday"], ["yy yyyy", DAY, "26 2026"], ["dddd, mmmm d, yyyy", LATER, "Monday, November 23, 2026"],
  ["yyyy-mm-dd hh:mm:ss", LATER + t(8, 15, 30), "2026-11-23 08:15:30"], ["m/d/yyyy", 1, "1/1/1900"], ["m/d/yyyy", 60, "2/29/1900"], ["m/d/yyyy", 61, "3/1/1900"],
  ["h:mm AM/PM", t(16, 36, 0), "4:36 PM"], ["hh:mm AM/PM", t(0, 5, 0), "12:05 AM"], ["h:mm:ss A/P", t(12, 30, 3), "12:30:03 P"], ["h:m", t(16, 5, 0), "16:5"], ["mm:ss", t(0, 5, 7), "05:07"], ["h:mm:ss.00", t(16, 36, 3.75), "16:36:03.75"],
  ["[h]:mm:ss", 1.25, "30:00:00"], ["[mm]:ss", t(1, 2, 16), "62:16"], ["[ss].00", t(1, 2, 15.8), "3735.80"], ["[hh]:mm", t(5, 0, 0), "05:00"],
];
const GENERAL: readonly Row[] = [
  [1234.5678, "1234.5678"], [2 / 3, "0.666666667"], [12345678901, "12345678901"], [123456789012, "1.23457E+11"], [1234567890.123, "1234567890"], [99999.999999, "100000"], [-1234567890123, "-1.23457E+12"], [1e20, "1E+20"], [0, "0"],
].map(([n, s]) => ["General", n as number, s as string] as const);

test.each([["a number", NUMBERS], ["a day and a time", DAYS], ["what has no format of its own", GENERAL]] as const)("%s shows as Excel shows it", (_, rows) => {
  expect(rows.map(([code, value]) => [code, value, shown(code, value)])).toEqual(rows);
});

test("the twelve months and the seven days have their names", () => {
  const months = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
  expect(months.map((_, k) => shown("mmmm mmm", D(2026, k + 1, 15)))).toEqual(months.map((m) => `${m} ${m.slice(0, 3)}`));
  const week = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
  expect(week.map((_, k) => shown("dddd ddd", D(2026, 11, 22 + k)))).toEqual(week.map((d) => `${d} ${d.slice(0, 3)}`));
});

test("a workbook that counts its days from 1904 shows its own day", () => {
  expect([shown("m/d/yyyy", 0, true), shown("dddd", 0, true), shown("m/d/yyyy", DAY - 1462, true)]).toEqual(["1/1/1904", "Friday", "3/5/2026"]);
});

test("a text stands at the @ of its section, and a yes, a no and an error as they are", () => {
  const text = (s: string): CellValue => ({ kind: "text", s });
  const cases: readonly (readonly [string, CellValue, string])[] = [
    [SALES, text("Q1"), "sales Q1"], ['@" units"', text("5"), "5 units"], ["0.00", text("abc"), "abc"], [";;;", text("abc"), ""], ["0;–0;;@", text("x"), "x"],
    ["0.00", { kind: "bool", b: false }, "FALSE"], ["0%", { kind: "error", e: "#DIV/0!" }, "#DIV/0!"],
  ];
  expect(cases.map(([code, value]) => shown(code, value))).toEqual(cases.map(([, , s]) => s));
});

test("a format that is not drawn is told, never shown wrong", () => {
  const cases: readonly (readonly [string, number])[] = [["[$-F800]dddd, mmmm dd, yyyy", DAY], ["[DBNum1]0", 5], ["yyyy", -1], ["[$-411]ggge", DAY], ["m/d/yyyy", 2_958_466]];
  expect(cases.map(([code, n]) => shown(code, n))).toEqual(cases.map(() => "not rendered"));
  expect([-3, -0.5, -0.00001234].map(generalText)).toEqual(["-3", "-0.5", "-0.00001234"]);
});
