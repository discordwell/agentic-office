// What a formula comes to when a workbook is saved: what Excel shows for it, or nothing (null) where that cannot be had here, so
// that Excel works it out. Tables of engine/contracts/fixtures/sheet are what Excel itself showed.
import { readFileSync } from "node:fs";
import { expect, test } from "vitest";
import { folderSaved } from "../testing/folder.ts";
import { worked, workedCases, type Case } from "../testing/worked.ts";
import { made } from "../testing/sheets.ts";

const table = (name: string): string[][] => readFileSync(new URL(`../fixtures/sheet/${name}`, import.meta.resolve("@agentic-office/contracts")), "utf8").split("\n").filter((l) => l !== "").map((l) => l.split("\t"));
const EPOCH = Date.UTC(1899, 11, 30), DAY = 86_400_000;
const serial = (day: string): number => (Date.parse(day) - EPOCH) / DAY;

/** The rows of a table that come to something else than Excel showed, which showed this many places of a number. */
async function otherwise(texts: readonly string[][], formulas: (row: number) => string[], from: number): Promise<string[]> {
  const width = formulas(1).length;
  const { values } = await worked(texts.map(([t = ""], k) => `A${k + 1}: '${t}`), texts.flatMap((_, k) => formulas(k + 1)));
  // Excel takes the year it is for a date typed without one, and the tables are of 2026.
  const year = (text: string, excel: string): string => {
    if (!/^(?:14 Dec(?:ember)?|1\/2|Dec-26|Dec 14)$/u.test(text) || !(Number(excel) > 0)) return excel;
    const d = new Date(EPOCH + Number(excel) * DAY);
    return String((Date.UTC(new Date().getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()) - EPOCH) / DAY);
  };
  return texts.flatMap(([text = "", ...excel], k) => excel.slice(from, from + width).flatMap((e, j) => {
    const want = year(text, e), v = values[k * width + j];
    const got = typeof v === "boolean" ? String(v).toUpperCase() : typeof v === "number" && !Number.isNaN(Number(want)) ? v.toFixed(want.split(".")[1]?.length ?? 0) : String(v);
    return got === want ? [] : [`${text} (${j}): Excel ${want}, here ${got}`];
  }));
}

test("a text that a formula reads as a time, a day or a number is what Excel reads in it", async () => {
  const forms = (r: number): string[] => [`IFERROR(TIMEVALUE(A${r}),"ERR")`, `IFERROR(DATEVALUE(A${r}),"ERR")`, `IFERROR(VALUE(A${r}),"ERR")`, `IFERROR(A${r}*1,"ERR")`, `IFERROR(A${r}+0,"ERR")`, `N(A${r})`, `IFERROR(ISNUMBER(--A${r}),"ERR")`];
  const texts = [...table("excel-text-readings.tsv").slice(1), ...table("excel-text-readings-2.tsv").slice(1)];
  expect([texts.length, await otherwise(texts, forms, 0)]).toEqual([138, []]);
  const whole = table("excel-formula-readings.tsv").slice(1);
  const { values } = await worked([], whole.map(([f = ""]) => `IFERROR(${f},"ERR")`));
  const wrong = whole.flatMap(([f, e = ""], k) => (typeof values[k] === "number" ? values[k].toFixed(e.split(".")[1]?.length ?? 0) : String(values[k]).toUpperCase()) === e.toUpperCase() ? [] : [`${f}: Excel ${e}, here ${values[k]}`]);
  expect([whole.length, wrong]).toEqual([34, []]);
});

test("a time or a day that a formula writes as text reads as Excel reads it, sheet by sheet, and only in the branch that is taken", async () => {
  const over = ["B2: 7pm", "B3: 19:00", "B4: '7:00pm", "B5: '14/12/2026", "B6: '3/4/2026"];
  const cases: Case[] = [
    ['TIMEVALUE(SUBSTITUTE(B2,"pm",":00pm"))*24', "#VALUE!"], ['ROUND(TIMEVALUE(SUBSTITUTE(B2,"pm"," pm"))*24,6)', 19], ["HOUR(B4)", "#VALUE!"], ["SIN(B4)", null], ["B5+7", "#VALUE!"], ["B6+7", serial("2026-03-04") + 7],
    ['IF(ISTEXT(B3),TIMEVALUE(SUBSTITUTE(B3,":",".")),"typed")', "typed"],
  ];
  expect(await workedCases(over, cases)).toEqual(cases);
  // Sheets of one layout, each formula at the same address and of its own sheet's text.
  const hour = (l: string[]): string[] => [...l, "C1: =TIMEVALUE(MID(A1,4,5))*24"];
  const r = await folderSaved(made({ Tarn: [["at 07:00"]], Quoin: [["at 09:30"]] }), { "sheets/Tarn.md": hour, "sheets/Quoin.md": hour });
  expect([r.result("Tarn!C1"), r.result("Quoin!C1")]).toEqual([7, 9.5]);
});

test("TEXT writes digits, money, percent and words as Excel does: a half goes away from zero, and a minus stays but before nothing", async () => {
  const codes = ["0", "#,##0", "0.0", "0.00", "0%", "0.0%", "#,##0.0", "0.000", "00", "000", "00.0", "0000", "00%"];
  const rows: readonly (readonly [number, string])[] = [
    [2.25, "2|2|2.3|2.25|225%|225.0%|2.3|2.250|02|002|02.3|0002|225%"], [2.675, "3|3|2.7|2.68|268%|267.5%|2.7|2.675|03|003|02.7|0003|268%"], [1.005, "1|1|1.0|1.01|101%|100.5%|1.0|1.005|01|001|01.0|0001|101%"],
    [-1234.5, "-1235|-1,235|-1234.5|-1234.50|-123450%|-123450.0%|-1,234.5|-1234.500|-1235|-1235|-1234.5|-1235|-123450%"], [-0.04, "0|0|0.0|-0.04|-4%|-4.0%|0.0|-0.040|00|000|00.0|0000|-04%"],
    [-0.4, "0|0|-0.4|-0.40|-40%|-40.0%|-0.4|-0.400|00|000|-00.4|0000|-40%"], [-2.5, "-3|-3|-2.5|-2.50|-250%|-250.0%|-2.5|-2.500|-03|-003|-02.5|-0003|-250%"], [0, "0|0|0.0|0.00|0%|0.0%|0.0|0.000|00|000|00.0|0000|00%"],
    [-0.005, "0|0|0.0|-0.01|-1%|-0.5%|0.0|-0.005|00|000|00.0|0000|-01%"], [12.345, "12|12|12.3|12.35|1235%|1234.5%|12.3|12.345|12|012|12.3|0012|1235%"],
  ];
  const cases = rows.flatMap(([n, shown], k) => shown.split("|").map((s, j): Case => [`TEXT(A${k + 1},"${codes[j]}")`, s]));
  expect(await workedCases(rows.map(([n], k) => `A${k + 1}: ${n}`), cases)).toEqual(cases);
  const dressed: Case[] = [
    ['TEXT(A1,"$#,##0")', "$1,235"], ['"Total "&TEXT(A1,"$#,##0.00")', "Total $1,234.50"], ['TEXT(A2,"$#,##0.00")', "-$56.25"], ['TEXT(A1,"€#,##0.00")', "€1,234.50"], ['TEXT(A1,"#,##0 ""kg""")', "1,235 kg"], ['TEXT(A1,"\\$#,##0")', "$1,235"],
    ['TEXT(A1,"[$£-809]#,##0.00")', "£1,234.50"], ['TEXT(A3,"$0.0%")', "$4.3%"], ['TEXT(A4,"$0.00")', "$0.00"], ['TEXT(1,"000")', "001"], ['TEXT(0.25,"0%")', "25%"], ['TEXT(12.5,"General")', "12.5"], ['TEXT(1/3,"@")', "0.333333333333333"], ['TEXT(TRUE,"0.00")', "TRUE"],
    ['TEXT(A1,"$#,##0;($#,##0)")', null], ['TEXT(A1,"0.0#")', null], ['TEXT(A1,"0.00E+00")', null], ['TEXT(A1,"# ?/?")', null], ['TEXT(1/30000,"@")', null],
  ];
  expect(await workedCases(["A1: 1234.5", "A2: -56.25", "A3: 0.0425", "A4: -0.004"], dressed)).toEqual(dressed);
});

test("TEXT writes a day and a time by the parts of its code, to the nearest second, and a time below zero is an error", async () => {
  const at = ["A1: 09:05", "A2: 14:30:20", "A3: 00:07", "A4: 12:00", "A5: =31.5/24", "A6: 2031-05-12 07:00:00", "A7: =47980+86399.7/86400", "A8: 'by hand", "A9: 22:00", "A10: 06:00", "A11: 2031-03-13", "A12: 60", "A13: 59", "A14: 61"];
  const cases = ([
    ["A1", "hh:mm", "09:05"], ["A1", "h:mm", "9:05"], ["A2", "hh:mm:ss", "14:30:20"], ["A2", "hh:mm AM/PM", "02:30 PM"], ["A3", "hh:mm AM/PM", "12:07 AM"], ["A4", "h.mm AM/PM", "12.00 PM"], ["A2", "mm:ss", "30:20"], ["A2", "hh", "14"], ["A2", 'hh""h""mm', "14h30"],
    ["A5", "[h]:mm", "31:30"], ["A5", "[hh]:mm:ss", "31:30:00"], ["A5", "[m]", "1890"], ["A6", "[h]:mm", "1151527:00"], ["A6", "dd/mm/yyyy hh:mm", "12/05/2031 07:00"], ["A6", "ddd d mmm, h.mm", "Mon 12 May, 7.00"], ["A6", "hh:mm mm/yy", "07:00 05/31"],
    ["A7", "d mmm hh:mm:ss", "13 May 00:00:00"], ["A8", "hh:mm", "by hand"], ["B1", "hh:mm", "00:00"], ["TRUE", "hh:mm", "TRUE"], ["A11", "d mmmm yyyy", "13 March 2031"], ["A11", "mmm yy", "Mar 31"], ["A11", "dddd, mmmm d, yyyy", "Thursday, March 13, 2031"],
    ["A12", "d mmmm yyyy", "29 February 1900"], ["A13", "dddd d mmm yy", "Tuesday 28 Feb 00"], ["A14", "dddd d mmmm yyyy", "Thursday 1 March 1900"], ["B1", "dd/mm/yyyy", "00/01/1900"], ["5", "d mmm yyyy", "5 Jan 1900"],
    ["A10-A9", "h:mm", "#VALUE!"], ["A10-A9", "[h]:mm:ss", "#VALUE!"], ["MOD(A10-A9,1)", "h:mm", "8:00"], ["A11", 'd ""of"" mmmm', null], ["A1", "hh:mm:ss.0", null],
  ] as const).map(([of, code, shown]): Case => [`TEXT(${of},"${code}")`, shown]);
  expect(await workedCases(at, cases)).toEqual(cases);
});

test("HOUR, MINUTE and SECOND give a time as it was typed, and a part of a second goes to the nearest one", async () => {
  const two = (n: number): string => String(n).padStart(2, "0");
  // A time of a late day is held as a number a hair under it or over it: around each half hour either shows.
  const times = Array.from({ length: 48 }, (_, k) => k * 1800).flatMap((s) => [s, s + 1, s + 1799]);
  const typed = times.map((s, k) => `A${k + 1}: 2031-05-12 ${two(Math.floor(s / 3600))}:${two(Math.floor(s / 60) % 60)}:${two(s % 60)}`);
  const cases = times.flatMap((s, k): Case[] => {
    const [h, m, sec] = [Math.floor(s / 3600), Math.floor(s / 60) % 60, s % 60];
    return [[`HOUR(A${k + 1})*10000+MINUTE(A${k + 1})*100+SECOND(A${k + 1})`, h * 10000 + m * 100 + sec], [`HOUR(A${k + 1}+TIME(1,0,0))`, (h + 1) % 24], [`TEXT(A${k + 1},"h:mm:ss AM/PM")`, `${((h + 11) % 12) + 1}:${two(m)}:${two(sec)} ${h < 12 ? "AM" : "PM"}`]];
  });
  expect(await workedCases(typed, cases)).toEqual(cases);
  const parts = ([["59.6/86400", 100], ["(3600-0.3)/86400", 10000], ["0.999999999", 0], ["65.8/86400", 106], ["65.2/86400", 105]] as const).map(([t, is]): Case => [`HOUR(${t})*10000+MINUTE(${t})*100+SECOND(${t})`, is]);
  expect(await workedCases([], parts)).toEqual(parts);
});

test("a number goes into a text with its first 15 digits, and is left for Excel where Excel may write it as a power of ten", async () => {
  const cells = ["A1: 4", "A2: =A1/3", "A3: =A1*1.1", "A4: wool", 'A5: =IF(A1>9,1,"")', "A6: 0.0001", "A7: -2.5", "A8: =1/30000", "A9: =10^15", "A10: =99999.9999999999", "A11: 999999999999999"];
  const cases: Case[] = [
    ['"x"&A2', "x1.33333333333333"], ['A3&" kg"', "4.4 kg"], ['A2*100&"%"', "133.333333333333%"], ['"is "&-A2', "is -1.33333333333333"], ["A4&A1&A7&A6&A13&TRUE", "wool4-2.50.0001TRUE"], ["A10&A11", "99999.9999999999999999999999999"], ['CONCATENATE(A4,"-",A2)', "wool-1.33333333333333"],
    ['CONCAT(A2,"/",A3:A5)', "1.33333333333333/4.4wool"], ['TEXTJOIN(";",TRUE,A1:A7)', "4;1.33333333333333;4.4;wool;0.0001;-2.5"], ['TEXTJOIN(";",FALSE,A3:A5,A13,"b")', "4.4;wool;;;b"], ["LEN(A2)", 16], ["RIGHT(A2,2)", "33"], ['SUBSTITUTE(A3,".",",")', "4,4"],
    ["UPPER(A2)", "1.33333333333333"], ["REPT(A3,2)", "4.44.4"], ['FIND(".",A3)', 2], ['IF(A3&""="4.4","same","other")', "same"], ['COUNTIF(A1:A3,">"&A1*1.1)', 0], ['COUNTIF(A1:A3,">="&A1*1.1)', 1],
    ['ROUND(-0.4,0)&"%"', "0%"], ['TRUNC(A7/10)&" kg"', "0 kg"], ['-A13&""', "0"], ["LEN(-A13)", 1], ['ROUND(A7,0)&"%"', "-3%"], ['"x"&A8', null], ["A9&A4", null], ['COUNTIF(A1:A9,">"&A8)', 6],
  ];
  expect(await workedCases(cells, cases)).toEqual(cases);
});
