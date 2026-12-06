// renderNumber on dates, times, text, booleans, errors and General. Expected texts come from Microsoft's public
// pages: the date and time code tables of "Number format codes" (NFC) and "Review guidelines for customizing a
// number format" (RG), "Excel incorrectly assumes that the year 1900 is a leap year" (LY), "Date systems in Excel"
// (DS), and the General rule of ISO/IEC 29500-1 18.8.30 on Microsoft's NumberingFormat class page (NF).
import { describe, expect, test } from "vitest";
import type { CellValue } from "@agentic-office/contracts";
import { renderNumber } from "./numfmt.ts";

/** A serial of the 1900 system for a date on or after 1 March 1900 (DS): days since 30 December 1899. */
const D = (y: number, m: number, d: number): number =>
  (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86_400_000;
/** A time as the fraction of a day it is. */
const t = (h: number, m: number, s: number): number => (h * 3600 + m * 60 + s) / 86_400;

type Row = readonly [code: string, value: number, shown: string];
const shown = (code: string, value: CellValue, date1904 = false): unknown =>
  renderNumber(value, code, date1904);
const number = (n: number): CellValue => ({ kind: "number", n });

const MONTHS = [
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
/** 22 to 28 November 2026 run Sunday to Saturday. */
const WEEK = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

/** NFC and RG's date table: m, mm, mmm, mmmm, mmmmm, d, dd, ddd, dddd, yy, yyyy. */
const DATES: readonly Row[] = [
  ["m", D(2026, 3, 5), "3"],
  ["mm", D(2026, 3, 5), "03"],
  ["mmm", D(2026, 3, 5), "Mar"],
  ["mmmm", D(2026, 3, 5), "March"],
  ["mmmmm", D(2026, 3, 5), "M"],
  ["d", D(2026, 3, 5), "5"],
  ["dd", D(2026, 3, 5), "05"],
  ["ddd", D(2026, 3, 5), "Thu"],
  ["dddd", D(2026, 3, 5), "Thursday"],
  ["yy", D(2026, 3, 5), "26"],
  ["yyyy", D(2026, 3, 5), "2026"],
  ["m/d/yyyy", D(2026, 3, 5), "3/5/2026"],
  ["d-mmm-yy", D(2026, 3, 5), "5-Mar-26"],
  ["d-mmm", D(2026, 3, 5), "5-Mar"],
  ["mmm-yy", D(2026, 3, 5), "Mar-26"],
  ["dd/mm/yy", D(2026, 3, 5), "05/03/26"],
  ["dd/mm/yyyy", D(2026, 11, 23), "23/11/2026"],
  ["yyyy-mm-dd", D(2026, 11, 23), "2026-11-23"],
  ["dddd, mmmm d, yyyy", D(2026, 11, 23), "Monday, November 23, 2026"],
  ["mmm d, yyyy", D(2026, 11, 23), "Nov 23, 2026"],
  ["mmmm yyyy", D(2026, 11, 23), "November 2026"],
  ["d mmmm", D(2026, 11, 23), "23 November"],
  ["d", D(2026, 1, 1), "1"],
  ["dd", D(2026, 1, 1), "01"],
  ["dd", D(2026, 1, 31), "31"],
  ["yy", D(2000, 6, 1), "00"],
  ["yyyy", D(1999, 12, 31), "1999"],
  ["yyyy-mm-dd hh:mm:ss", D(2026, 11, 23) + t(8, 15, 30), "2026-11-23 08:15:30"],
  ["m/d/yyyy h:mm", D(2026, 3, 5) + t(14, 30, 0), "3/5/2026 14:30"],
  ["h:mm", D(2026, 11, 23) + 0.5, "12:00"],
  ...MONTHS.map((name, k): Row => ["mmm", D(2026, k + 1, 15), name.slice(0, 3)]),
  ...MONTHS.map((name, k): Row => ["mmmm", D(2026, k + 1, 15), name]),
  ...MONTHS.map((name, k): Row => ["mmmmm", D(2026, k + 1, 15), name.charAt(0)]),
  ...WEEK.map((name, k): Row => ["dddd", D(2026, 11, 22 + k), name]),
  ...WEEK.map((name, k): Row => ["ddd", D(2026, 11, 22 + k), name.slice(0, 3)]),
];

/** LY: Excel's 1900 system counts a 29 February 1900, serial 60. */
const LEAP: readonly Row[] = [
  ["m/d/yyyy", 1, "1/1/1900"],
  ["m/d/yyyy", 59, "2/28/1900"],
  ["m/d/yyyy", 60, "2/29/1900"],
  ["m/d/yyyy", 61, "3/1/1900"],
  ["d-mmm-yy", 32, "1-Feb-00"],
];

/** DS: the 1904 system's day 0 is 1 January 1904, and a date's serial is 1,462 less than in the 1900 system. */
const SYSTEM_1904: readonly Row[] = [
  ["m/d/yyyy", 0, "1/1/1904"],
  ["m/d/yyyy", 1, "1/2/1904"],
  ["m/d/yyyy", D(2026, 3, 5) - 1462, "3/5/2026"],
  ["dddd", 0, "Friday"],
];

/** NFC and RG's time tables, AM/PM and A/P, elapsed time and fractions of a second. */
const TIMES: readonly Row[] = [
  ["h AM/PM", t(4, 0, 0), "4 AM"],
  ["h:mm AM/PM", t(16, 36, 0), "4:36 PM"],
  ["h:mm:ss A/P", t(16, 36, 3), "4:36:03 P"],
  ["h:mm:ss.00", t(16, 36, 3.75), "16:36:03.75"],
  ["[h]:mm", t(1, 2, 0), "1:02"],
  ["[mm]:ss", t(1, 2, 16), "62:16"],
  ["[ss].00", t(1, 2, 15.8), "3735.80"],
  ["h", t(16, 5, 0), "16"],
  ["hh", t(4, 5, 0), "04"],
  ["h:m", t(16, 5, 0), "16:5"],
  ["h:mm", t(16, 5, 0), "16:05"],
  ["h:mm:s", t(16, 5, 7), "16:05:7"],
  ["h:mm:ss", t(16, 5, 7), "16:05:07"],
  ["m:ss", t(0, 4, 5), "4:05"],
  ["mm:ss", t(0, 5, 7), "05:07"],
  ["mmss.0", t(0, 5, 7.3), "0507.3"],
  ["[h]", 2, "48"],
  ["[m]", t(1, 30, 0), "90"],
  ["[s]", t(0, 1, 1), "61"],
  ["[h]:mm:ss", 1.25, "30:00:00"],
  ["[h]:mm:ss", 1.5, "36:00:00"],
  ["[h]:mm", 1 + t(1, 30, 0), "25:30"],
  ["[hh]:mm", t(5, 0, 0), "05:00"],
  ["hh:mm AM/PM", t(0, 5, 0), "12:05 AM"],
  ["hh:mm AM/PM", t(13, 5, 0), "01:05 PM"],
  ["h A/P", t(15, 0, 0), "3 P"],
  ["h:mm AM/PM", t(9, 5, 0), "9:05 AM"],
  ["h:mm AM/PM", t(0, 0, 0), "12:00 AM"],
  ["h:mm AM/PM", t(12, 30, 0), "12:30 PM"],
  ["h:mm:ss AM/PM", t(23, 59, 59), "11:59:59 PM"],
  ["h:mm:ss AM/PM", t(0, 0, 1), "12:00:01 AM"],
  ["h:mm", t(9, 5, 0), "9:05"],
  ["h:mm", t(23, 59, 0), "23:59"],
  ["h:mm:ss", t(9, 5, 7), "9:05:07"],
  ["hh:mm:ss", 0, "00:00:00"],
];

/** NF's General: up to 11 characters with the point, sign aside, and scientific past that. */
const GENERAL: readonly Row[] = [
  ["General", 1234, "1234"],
  ["General", 0.5, "0.5"],
  ["General", -12.25, "-12.25"],
  ["General", 1 / 3, "0.333333333"],
  ["General", 2 / 3, "0.666666667"],
  ["General", 123456789012, "1.23457E+11"],
  ["General", 12345678901, "12345678901"],
  ["General", 0, "0"],
  ["General", 1e20, "1E+20"],
  ["General", 1234.5678, "1234.5678"],
  ["General", 100000, "100000"],
  ["General", 0.1, "0.1"],
  ["General", 0.001, "0.001"],
  ["General", 123.456, "123.456"],
  ["General", 1234567890.123, "1234567890"],
  ["General", 99999.999999, "100000"],
  ["General", 2.5, "2.5"],
  ["General", -0.75, "-0.75"],
  ["General", 3.14159265358979, "3.141592654"],
  ["General", -1234567890123, "-1.23457E+12"],
  ['"Qty: "General', 12, "Qty: 12"],
  ["General;-General", -5, "-5"],
  ['General" pcs"', 3, "3 pcs"],
];

describe.each([
  ["date codes", DATES, false],
  ["1900 leap year", LEAP, false],
  ["1904 date system", SYSTEM_1904, true],
  ["time codes", TIMES, false],
  ["General format", GENERAL, false],
] as const)("Microsoft's %s", (_, rows, date1904) => {
  test.each(rows)("%s shows %s as %j", (code, value, expected) => {
    expect(shown(code, number(value), date1904)).toEqual({ shown: expected });
  });
});

/** NFC: @ places the text; a code with no text section shows text as typed; a fourth section is text's. */
const TEXTS: readonly (readonly [code: string, value: CellValue, shown: string])[] = [
  ["@", { kind: "text", s: "abc" }, "abc"],
  ['"gross receipts for "@', { kind: "text", s: "May" }, "gross receipts for May"],
  ['@" units"', { kind: "text", s: "5" }, "5 units"],
  ['"["@"]"', { kind: "text", s: "x" }, "[x]"],
  ["0", { kind: "text", s: "abc" }, "abc"],
  ["0.00", { kind: "text", s: "text" }, "text"],
  ['0;0;0;"<"@">"', { kind: "text", s: "y" }, "<y>"],
  [";;;", { kind: "text", s: "abc" }, ""],
  ['[Blue]#,##0.00_);[Red](#,##0.00);0.00;"sales "@', { kind: "text", s: "Q1" }, "sales Q1"],
  ["0;–0;;@", { kind: "text", s: "x" }, "x"],
  ["General", { kind: "text", s: "hi" }, "hi"],
  ["General", { kind: "bool", b: true }, "TRUE"],
  ["0.00", { kind: "bool", b: false }, "FALSE"],
  ["General", { kind: "error", e: "#N/A" }, "#N/A"],
  ["0%", { kind: "error", e: "#DIV/0!" }, "#DIV/0!"],
];

describe("Microsoft's text section, and values no number format changes", () => {
  test.each(TEXTS)("%s shows %j as %j", (code, value, expected) => {
    expect(shown(code, value)).toEqual({ shown: expected });
  });
});

describe("what renderNumber does not draw gives notRendered, and the view shows the raw value", () => {
  test.each([
    ["[$-F800]dddd, mmmm dd, yyyy", D(2026, 3, 5)],
    ["[DBNum1]0", 5],
    ["yyyy", -1],
    ["[$-411]ggge", D(2026, 3, 5)],
    ["m/d/yyyy", 2_958_466],
  ] as const)("%s on %s", (code, value) => {
    expect(shown(code, number(value))).toEqual({ notRendered: true });
  });
});
