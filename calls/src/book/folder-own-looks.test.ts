// The looks a save gives by itself: the number format a cell keeps, takes from its neighbours or its formula, a state's colour, a new sheet's headings.
import { expect, test } from "vitest";
import { folderSaved } from "../testing/folder.ts";
import { HEAD, made, type Rows, type Typed } from "../testing/sheets.ts";

const MONEY = { numFmt: '"$"#,##0.00' }, SHARE = { numFmt: "0.0%" };
const head = (v: string): Typed => ({ v, s: HEAD });
const GARBOARD = made({
  Garboard: [["Spar", "Tally", "Share"].map(head), ["Strake", { v: 12.5, s: MONEY }, { v: 0.25, s: SHARE }], ["Thwart", { v: 4.25, s: MONEY }, { v: 0.5, s: SHARE }], ["Rowlock", { v: 30, s: MONEY }, { v: 0.1, s: SHARE }], [{ v: "Batten", s: { font: { italic: true, color: "C00000" } } }, { f: "SUM(B2:B4)", v: 46.75, s: MONEY }]],
});

test("a cell keeps its number format and its own colours under a new look, but takes the format of a cell it is to be like", async () => {
  const r = await folderSaved(GARBOARD, { "format.md": (l) => [...l, "A5:B5: bold · border", "B2: like A1", "C2: size 14", "A2: like B2"] });
  expect(r.lines("format.md").slice(1)).toEqual(["A1:C1: bold · fill D9E1F2", 'A2:B2: number "$"#,##0.00 · bold · fill D9E1F2', "C2: number 0.0% · size 14", 'B3:B4: number "$"#,##0.00', "C3:C4: number 0.0%", "A5: bold · italic · color C00000 · border", 'B5: number "$"#,##0.00 · bold · border']);
  const typed = await folderSaved(GARBOARD, { "sheets/Garboard.md": (l) => [...l, "A7: 2026-03-02", "B7: 12.5%", "C7: 07:30"], "format.md": (l) => [...l, "A7:C7: size 9"] });
  expect(["A7", "B7", "C7"].map(typed.code)).toEqual(["yyyy-mm-dd", "0.0%", "h:mm"]);
});

test("a number typed right under a column of amounts is one, and one typed further off is not", async () => {
  const r = await folderSaved(GARBOARD, { "sheets/Garboard.md": (l) => [...l, "A6: Keel", "B6: 7", "B8: 5"] });
  expect(["B6", "B8"].map(r.code)).toEqual(['"$"#,##0.00', "General"]);
  expect(r.lines("format.md")).toContain("A5: italic · color C00000");
});

test("a formula shows as what it gives: money of money, a share of shares, a day or a time, and a ratio or a count plain", async () => {
  const [M, G] = ['"$"#,##0.00', "General"];
  const cases: Readonly<Record<string, string>> = {
    "=B2*2": M, "=SUM(B2:B4)": M, "=AVERAGE(B2:B4)": M, "=B2*C2": M, "=ROUND(B2,0)": M, "=B2/B3": G, "=COUNT(B2:B4)": G,
    "=C2+C3": "0.0%", "=DATE(2027,1,2)": "yyyy-mm-dd", "=DATE(2027,1,2)-DATE(2026,1,2)": G, "=TIME(7,30,0)": "hh:mm",
  };
  const r = await folderSaved(GARBOARD, { "sheets/Garboard.md": (l) => [...l, ...Object.keys(cases).map((f, k) => `${String.fromCharCode(69 + k)}2: ${f}`), "D9: =B2*3"], "format.md": (l) => [...l, "D9: number General"] });
  expect(Object.fromEntries(Object.keys(cases).map((f, k) => [f, r.code(`${String.fromCharCode(69 + k)}2`)]))).toEqual(cases);
  expect(r.code("D9")).toBe(G);
  const coins: Rows = [["Skiff", { v: 4, s: { numFmt: "[$€-2]\\ #,##0" } }, { v: 5, s: MONEY }]];
  const two = await folderSaved(made({ Dues: coins }), { "sheets/Dues.md": (l) => [...l, "A3: =B1*2", "B3: =B1+C1"] });
  expect(["A3", "B3"].map(two.code)).toEqual(["[$€-2]\\ #,##0", G]);
});

test("a state typed anew takes the fill and the font its word has elsewhere in the column, and one never seen takes none", async () => {
  const look = { out: { fill: "FCE4D6" }, in: { fill: "E2EFDA" }, late: { fill: "F8CBAD", font: { bold: true } } };
  const loan = (tool: string, state: keyof typeof look, fee: number): Typed[] => [tool, { v: state, s: look[state] }, fee];
  const file = made({ Loans: [["Tool", "State", "Fee"].map(head), loan("T0", "out", 0), loan("T1", "in", 1), loan("T2", "late", 2), loan("T3", "out", 3), loan("T4", "in", 4)] });
  const r = await folderSaved(file, { "sheets/Loans.md": (l) => [...l.map((x) => x.replace("T0 | out", "T0 | late")), "+ | T6 | in | 9", "+ | T7 | late | 2", "+ | T8 | lost | 2"] });
  expect(r.lines("format.md").slice(2)).toEqual(["B2: bold · fill F8CBAD", "B3: fill E2EFDA", "B4: bold · fill F8CBAD", "B5: fill FCE4D6", "B6:B7: fill E2EFDA", "B8: bold · fill F8CBAD"]);
});

test("on a new sheet the headings over figures stand right, words right of figures stand a step off, and a line's own side is kept", async () => {
  const dues = ["1 | Boat | Hours | Note | Fee", "2 | Gig | 4 | sound | 3", "3 | Skiff | 12 | leaks | 4", "4 | Punt | 9 | sound | 5"];
  const r = await folderSaved(made({ Plan: [] }), { "book.md": (l) => [...l, "2. Dues"], "sheets/Dues.md": () => dues, "format.md": (l) => [...l, "## Dues", "A1:D1: bold", "D1: align center"] });
  expect(r.lines("format.md").slice(2)).toEqual(["A1: bold", "B1: bold · align right", "C1: bold · align left · indent 1", "D1: bold · align center", "C2:C4: align left · indent 1"]);
  const old = await folderSaved(made({ Dues: [["Boat"]] }), { "sheets/Dues.md": () => dues });
  expect(old.lines("format.md").slice(1)).toEqual([]);
});
