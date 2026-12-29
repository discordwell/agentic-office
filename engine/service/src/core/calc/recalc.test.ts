// What working a workbook out anew after a change writes, and what it says of it.
import { expect, test } from "vitest";
import type { Calculator, RecalcFacts, Trust } from "@agentic-office/contracts";
import type { CellAt, SheetKey } from "@agentic-office/types";
import { packagePart, replaceParts } from "../opc/index.ts";
import { partOfBook, recalculate, type BatchRecalc } from "./index.ts";
import { book, failing, num, row, scripted, sheet, sheetData, type Book } from "./fixtures/calc.fixture.ts";

const at = (r: number, col: number): CellAt => ({ sheet: 1 as SheetKey, row: r, col });
const run = (b: Book, set: readonly CellAt[], calculator: Calculator, trust: (at: CellAt) => Trust | undefined = () => "agrees"): Promise<BatchRecalc> =>
  recalculate({ doc: b.doc, model: b.model, set, rewritten: [], trusted: () => Promise.resolve(trust), baseFlag: false, calculator, deadlineMs: 3_000, today: "2026-11-23" });
const ran = (f: RecalcFacts): Extract<RecalcFacts, { ran: true }> => {
  if (!f.ran) throw new Error(`the batch did not run: ${f.why}`);
  return f;
};
const left = (r: BatchRecalc): string[] => ran(r.facts).notComputed.map((n) => `${n.at} ${n.why}`).toSorted();

test("a formula that the change reaches takes its new value, and another keeps the one it has", async () => {
  const b = sheet([row(1, [["A1", "<v>5</v>"], ["B1", "<f>A1*2</f><v>2</v>"], ["C1", "<f>Z1+1</f><v>7</v>"]])]);
  const r = await run(b, [at(1, 1)], scripted({ "1!B1": num(10), "1!C1": num(1) }));
  const written = replaceParts(b.doc, r.edits);
  const text = written.ok ? packagePart(written.doc, "/xl/worksheets/sheet1.xml")?.xml?.text : "";
  expect(text).toContain('<c r="B1"><f>A1*2</f><v>10</v></c><c r="C1"><f>Z1+1</f><v>7</v></c>');
  expect([r.recalculated, r.fullCalcOnLoad]).toEqual([[at(1, 2)], false]);
});

test("the figures that moved are counted without those that were typed, those of other sheets first, then the largest", async () => {
  const cells = row(1, [["A1", "<v>2</v>"], ["B1", "<f>A1</f><v>1</v>"], ["C1", "<f>A1*100</f><v>100</v>"], ["D1", "<f>A1*3</f>"]]);
  const b = book({ sheets: [{ name: "S", body: sheetData(cells) }, { name: "T", body: sheetData(row(1, [["A1", "<f>S!A1+1</f><v>2</v>"]])) }] });
  const f = ran((await run(b, [at(1, 1), at(1, 4)], scripted({ "1!B1": num(2), "1!C1": num(200), "1!D1": num(6), "2!A1": num(3) }))).facts);
  expect([f.changed, f.bySheet, f.top.map((t) => `${t.at} ${t.before} ${t.after}`)]).toEqual([3, [{ sheet: "S", cells: 2 }, { sheet: "T", cells: 1 }], ["T!A1 2 3", "S!B1 1 2", "S!C1 100 200"]]);
});

test("a result that cannot be had here is left to Excel, with all that reads it", async () => {
  const b = sheet([row(1, [["A1", "<v>1</v>"], ["B1", "<f>A1+1</f><v>99</v>"], ["C1", '<f t="array" ref="C1:C2">B1*{1;2}</f><v>198</v>', 'cm="1"']]), row(2, [["C2", "<v>396</v>"]])]);
  const r = await run(b, [at(1, 1)], scripted({ "1!B1": num(2), "1!C1": num(2), "1!C2": num(4) }), (c) => (c.col === 2 ? "unsupported" : "agrees"));
  expect([left(r), r.fullCalcOnLoad]).toEqual([["S!B1 engine_lacks", "S!C1 depends_on_not_computed", "S!C2 depends_on_not_computed"], true]);
});

test("a list that a formula makes, and that would now be longer than the file has it, is left to Excel whole", async () => {
  const list = (ref: string, more: string) => sheet([row(1, [["A1", "<v>1</v>"], ["C1", `<f t="array" ref="${ref}">_xlfn._xlws.FILTER(A1:A3,A1:A3&gt;1)</f><v>2</v>`, 'cm="1"']]), row(2, [["A2", "<v>2</v>"]]).replace("</row>", `${more}</row>`), row(3, [["A3", "<v>3</v>"]])]);
  const engine = scripted({ "1!C1": num(5), "1!C2": num(2), "1!C3": num(3) });
  expect(left(await run(list("C1:C2", '<c r="C2"><v>3</v></c>'), [at(1, 1)], engine))).toEqual(["S!C1 spill_resized", "S!C2 spill_resized"]);
  expect(left(await run(list("C1", ""), [at(1, 1)], engine))).toEqual(["S!C1 spill_resized"]);
});

test("an error that a change makes is said with the cell it comes from", async () => {
  const b = sheet([row(1, [["A1", "<v>0</v>"], ["B1", "<f>10/A1</f><v>5</v>"]])]);
  const f = ran((await run(b, [at(1, 1)], scripted({ "1!B1": { kind: "error", e: "#DIV/0!" } }))).facts);
  expect(f.newErrors).toEqual([{ at: "S!B1", error: "#DIV/0!", formula: "=10/A1", cause: "S!A1" }]);
});

test("where the time runs out no result is written, and Excel is to work the workbook out as it opens", async () => {
  const b = sheet([row(1, [["A1", "<v>1</v>"], ["B1", "<f>A1+1</f><v>2</v>"], ["C1", "<f>B1+1</f><v>3</v>"]])]);
  const r = await run(b, [at(1, 1)], failing("deadline"));
  expect([r.facts, r.fullCalcOnLoad]).toMatchObject([{ ran: false, blanked: 2 }, true]);
});

test("a formula is worked out from every cell it reads, in whatever order the file has its rows", () => {
  const { model } = sheet([row(9, [["C9", "<f>SUM(A1:A3)</f><v>6</v>"]]), ...[1, 2, 3].map((r) => row(r, [[`A${r}`, `<v>${r}</v>`]]))]);
  const [part] = partOfBook(model, [at(9, 3)]).model.sheets;
  expect([1, 2, 3].map((r) => part?.cells.get(r, 1)?.cached)).toEqual([1, 2, 3].map((n) => ({ kind: "number", n })));
});
