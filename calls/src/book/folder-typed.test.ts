// Lines typed in a sheet's file as a person writes them: what the cells hold then, in which number format, and what stays text.
import { expect, test } from "vitest";
import { cells, folderSaved, type FolderSaved } from "../testing/folder.ts";
import { made, rows, type Rows } from "../testing/sheets.ts";

const typed = (lines: readonly string[], rowsOf: Rows = []): Promise<FolderSaved> => folderSaved(made({ Sheet1: rowsOf }), { "sheets/Sheet1.md": (l) => [...l, ...lines] });
const at = (h: number, m: number, s = 0): number => Number(((h * 3600 + m * 60 + s) / 86_400).toFixed(9));

/** What is typed, the number the cell holds, its number format, and what the folder shows after, where that is not what was typed. */
const NUMBERS: readonly (readonly [string, number, string, string?])[] = [
  ["+5", 5, "General", "5"], ["-0.25", -0.25, "General"], ["123456789012345", 123_456_789_012_345, "General"],
  ["1,500", 1500, "#,##0"], ["1,500.50", 1500.5, "#,##0.00"], ["(1,200)", -1200, "#,##0 ;(#,##0)"], ["(1,200.75)", -1200.75, "#,##0.00;(#,##0.00)"],
  ["$1,500", 1500, '"$"#,##0_);\\("$"#,##0\\)'], ["$1,500.00", 1500, '"$"#,##0.00_);\\("$"#,##0.00\\)'],
  ["£12.50", 12.5, '"£"#,##0.00'], ["£-4", -4, '"£"#,##0', "-£4"], ["12,50 €", 12.5, '#,##0.00\\ "€"', "12.50 €"], ["1.234,50 €", 1234.5, '#,##0.00\\ "€"', "1,234.50 €"],
  ["CHF 1'200.50", 1200.5, '"CHF"\\ #,##0.00', "CHF 1,200.50"], ["₹1,20,000", 120_000, '"₹"#,##0', "₹120,000"], ["250 kr", 250, '#,##0\\ "kr"'],
  ["5%", 0.05, "0%"], ["12.5%", 0.125, "0.0%"], ["-7%", -0.07, "0%"], ["20 %", 0.2, "0%", "20%"], ["(12.5%)", -0.125, "0.0%_);\\(0.0%\\)"],
  ["07:30", at(7, 30), "h:mm"], ["18:15:20", at(18, 15, 20), "h:mm:ss"], ["7:30 PM", at(19, 30), "h:mm AM/PM", "19:30"], ["12:00 AM", 0, "h:mm AM/PM", "00:00"], ["7 PM", at(19, 0), "h:mm AM/PM", "19:00"],
  ["25:30", at(25, 30), "[h]:mm:ss"], ["1 1/2", 1.5, "# ?/?"], ["-1 1/4", -1.25, "# ?/?"], ["2 5/16", 2.3125, "# ??/??"],
  ["2031-05-12", 47_980, "yyyy-mm-dd"], ["2031-05-12 7:30 PM", 47_980.8125, "yyyy-mm-dd hh:mm", "2031-05-12 19:30"],
];

test("a number, an amount, a share, a time, a day or a fraction typed as people write it is that number and shows as typed", async () => {
  const r = await typed(NUMBERS.map(([t], k) => `B${k + 1}: ${t}`));
  const got = NUMBERS.map(([t], k) => [t, Number(Number(r.held(`B${k + 1}`)).toFixed(9)), r.code(`B${k + 1}`)]);
  expect(got).toEqual(NUMBERS.map(([t, n, code]) => [t, n, code]));
  expect(r.rows().map((l) => l.replace(/^B\d+: /u, "").trimEnd())).toEqual(NUMBERS.map(([t, , , shown]) => shown ?? t));
  const again = await typed(r.rows());
  expect(NUMBERS.map((_, k) => again.held(`B${k + 1}`))).toEqual(NUMBERS.map((_, k) => r.held(`B${k + 1}`)));
});

test("a telephone number, a card, a code with a nought before it and what reads two ways stay the text typed", async () => {
  const kept = ["+44 1632 960001", "555 0100", "4000 1234 5678 9010", "4000123456789010", "0044 1632 960004", "007", "+007", "(020) 7946 0000", "1 200", "£12-£15", "€1.200", "£5 each", "7:30PM", "13:30 PM", "7:75", "3/4", "16:9", "1 1/0", "1850-03-01", "1899-12-31"];
  const r = await typed([...kept, "'7:30 PM", "'=A1"].map((t, k) => `A${k + 1}: ${t}`));
  expect([...kept, "", ""].map((_, k) => r.held(`A${k + 1}`))).toEqual([...kept, "7:30 PM", "=A1"]);
  expect(r.rows()).toEqual([...kept, "'7:30 PM", "'=A1"].map((t, k) => `A${k + 1}: ${t}`));
});

test("a cell with a number format of its own keeps it whatever is typed, and a time no clock shows is not written", async () => {
  const own = (code: string, v = 1): Rows[number][number] => ({ v, s: { numFmt: code } });
  const file = made({ Sheet1: [["Stint", own("0.00"), own("h:mm", 0.25), own('"$"#,##0.00', 9), own("[h]:mm", 26.25 / 24)]] });
  const r = await folderSaved(file, { "sheets/Sheet1.md": (l) => {
    expect(l).toEqual(expect.arrayContaining(["E1: 26:15"]));
    return [...l.filter((x) => !/^[BCDE]1/u.test(x)), "B1: 5%", "C1: 25:30", "D1: £8", "E1: 07:30", "A2: 2026-01-05 25:30", "A3: 12"];
  } });
  expect(["B1", "C1", "D1", "E1"].map((c) => [r.held(c), r.code(c)])).toEqual([[0.05, "0.00"], [25.5 / 24, "h:mm"], [8, '"$"#,##0.00'], [0.3125, "[h]:mm"]]);
  expect([r.held("A2"), r.held("A3"), r.not.length]).toEqual([null, 12, 1]);
});

test("of two lines for one cell the later is written, a range's or a cell's, but a formula stands against words and the first range of formulas", async () => {
  const r = await typed(["A1:A3: 5", "A2: 1", "B1: 1", "B1:B2: 5", "C1:C3: =A1*3", "C2:C4: =A2*4", "D1: =A1*2", "D1: ask the miller"]);
  expect(cells(r)).toEqual({ A1: 5, A2: 1, A3: 5, B1: 5, B2: 5, C1: "=A1*3", C2: "=A2*3", C3: "=A3*3", D1: "=A1*2" });
  expect(r.not).toHaveLength(2);
});

test("a formula past what Excel takes and a text longer than a cell are not written, and the lines beside them are", async () => {
  const nested = `=${"IF(A1,".repeat(70)}1${")".repeat(70)}`;
  const r = await typed(["A1: 1", `A2: =${rows(1, 2000, () => "A1").join("+")}`, `A3: ${nested}`, `A4: =${rows(1, 5000, () => "A1").join("+")}`, `A5: ${"x".repeat(32_768)}`, "A6: =SUM(A1", "A7: =NOSUCH(A1)", "A8: 8"]);
  expect([r.held("A1"), typeof r.held("A2"), r.held("A8")]).toEqual([1, "string", 8]);
  expect(["A3", "A4", "A5", "A6", "A7"].map((c) => r.held(c))).toEqual([null, null, null, null, null]);
  expect(r.not).toHaveLength(5);
});
