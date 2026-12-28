// The workbook behind a chart, which "Edit Data" opens: a name that goes out of the chart goes out of its other cells, is
// told of where it stays, and all that the chart does not draw can be taken out.
import { box } from "@agentic-office/bench/generator/pptx";
import { packageParts, partBytes, DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { expect, test } from "vitest";
import { change, check, make, read, type DeckEdit, type Note } from "./index.ts";
import { book, type SheetGiven } from "./testing/book.ts";
import { charted, cellsOf } from "./testing/charts.ts";
import { deckOf, title, withBook } from "./testing/deck.ts";
import { BY, changed, reading } from "./testing/edits.ts";

const CHART = "/ppt/charts/chart1.xml";
const FEES: SheetGiven["rows"] = [[null, "Fees"], ["Weston", 3], ["Per", 4]];

/** A deck with a chart of two boats' fees, drawn from A1:B3 of the first of these sheets, "Fees". */
const fees = (rows: SheetGiven["rows"], others: readonly SheetGiven[], more: Partial<SheetGiven> = {}): Uint8Array =>
  withBook(
    deckOf([{ layout: "Title Only", pieces: [title("Fees"), { kind: "chart", name: "Fees", box: box(1, 2, 8, 4), chart: 0 }] }], { charts: [{ title: "Fees", categories: ["Weston", "Per"], series: [{ name: "Fees", values: [3, 4] }] }] }),
    CHART,
    book([{ name: "Sheet1", rows, ...more }, ...others]),
  );
const chartOf = async (file: Uint8Array): Promise<string> => (await reading(file)).lines.find((l) => l.chart !== undefined)?.line ?? "";
const lowe = async (file: Uint8Array): Promise<DeckEdit> => ({ chart: await chartOf(file), categories: ["Lowe", "Per"] });

/** What the cells of the chart's workbook show and hold, by sheet and address. */
async function cellsIn(file: Uint8Array): Promise<Record<string, unknown>> {
  const r = await read(bookIn(file));
  if (!r.ok || r.format !== "workbook") throw new Error("the workbook does not read");
  return Object.fromEntries(r.cells.map((c) => [`${c.sheet}!${c.cell}`, c.formula === null ? c.value : `${c.formula} → ${String(c.value)}`]));
}
function bookIn(file: Uint8Array): Uint8Array {
  const r = openPackage(file, DEFAULT_LIMITS, ["presentation", "wordprocessing"]);
  const part = r.ok ? packageParts(r.doc).find((p) => p.name.endsWith(".xlsx")) : undefined;
  const bytes = r.ok && part !== undefined ? partBytes(r.doc, part.name) : undefined;
  if (bytes?.ok !== true) throw new Error("no workbook");
  return bytes.bytes;
}
const codes = (notes: readonly Note[]): string[] => notes.map((n) => n.code);

test("a cell that says only the name that is out of the chart gets the new one, and a note tells where it stands still", async () => {
  const file = fees([...FEES, [], ["Weston", "Weston asked for more"]], [{ name: "All", rows: [["Who", "Since"], ["Weston", 2019], ["Per", 2020], ["Weston Boats", 2021]] }]);
  const done = await changed(file, [await lowe(file)]);
  expect(await cellsIn(done.file)).toEqual({ "Sheet1!B1": "Fees", "Sheet1!A2": "Lowe", "Sheet1!B2": 3, "Sheet1!A3": "Per", "Sheet1!B3": 4, "Sheet1!A5": "Lowe", "Sheet1!B5": "Weston asked for more", "All!A1": "Who", "All!B1": "Since", "All!A2": "Lowe", "All!B2": 2019, "All!A3": "Per", "All!B3": 2020, "All!A4": "Weston Boats", "All!B4": 2021 });
  expect(done.notes).toMatchObject([{ code: "in_chart_book", line: await chartOf(done.file), words: ["Weston"], cells: [{ sheet: "Sheet1", cells: ["B5"] }, { sheet: "All", cells: ["A4"] }] }]);
  const since = await check(done.file, { against: file });
  expect(since.ok && since.found.map((f) => [f.code, f.said.includes("All!A4")])).toEqual([["left_behind_chart_words", true]]);
});

test("a name that a formula has in quotes or that heads a table stays, and one that is looked for by its cell changes wherever it stands", async () => {
  const quoted = fees(FEES, [{ name: "All", rows: [["Weston", 1], ["Per", { f: 'COUNTIF(A1:A1,"Weston")', v: 1 }]] }]);
  const headed = fees(FEES, [{ name: "All", rows: [["Weston", "Per"], [1, 2]], table: { name: "Boats", ref: "A1:B2", columns: ["Weston", "Per"] } }]);
  const summed = fees(FEES, [{ name: "All", rows: [["Weston", 1], ["Weston", 2], ["Sum", { f: "SUMIF(A1:A2,Sheet1!A2,B1:B2)", v: 3 }]] }]);
  const after = async (file: Uint8Array): Promise<readonly [Record<string, unknown>, string[]]> => {
    const done = await changed(file, [await lowe(file)]);
    return [await cellsIn(done.file), codes(done.notes)];
  };
  expect(await after(quoted)).toMatchObject([{ "Sheet1!A2": "Lowe", "All!A1": "Weston" }, ["in_chart_book"]]);
  expect(await after(headed)).toMatchObject([{ "Sheet1!A2": "Lowe", "All!A1": "Weston" }, ["in_chart_book"]]);
  expect(await after(summed)).toMatchObject([{ "Sheet1!A2": "Lowe", "All!A1": "Lowe", "All!A2": "Lowe", "All!B3": "=SUMIF(A1:A2,Sheet1!A2,B1:B2) → 3" }, []]);
});

test("trimmed, the workbook has the cells of the chart, a formula where all it reads stays and its value elsewhere", async () => {
  const file = fees([[null, "Fees"], ["Weston", { f: "B3-1", v: 3 }], ["Per", { f: "All!B1*2", v: 4 }], ["Weston", "asked for more"]], [{ name: "All", rows: [["Weston", 2]] }, { name: "Weston", rows: [["Paid"]], state: "hidden" }]);
  const chart = await chartOf(file);
  const done = await changed(file, [{ line: (await reading(file)).lines.find((l) => l.kind === "box")?.line ?? "", words: "Fees of 2027" }, { chart, categories: ["Lowe", "Per"], trim: true }]);
  expect(await cellsIn(done.file)).toEqual({ "Sheet1!B1": "Fees", "Sheet1!A2": "Lowe", "Sheet1!B2": "=B3-1 → 3", "Sheet1!A3": "Per", "Sheet1!B3": 4 });
  expect(done.changes.map((c) => c.edit)).toEqual([0, 1]);
  expect(done.notes).toMatchObject([{ code: "chart_trimmed", line: chart, said: expect.stringContaining("2 sheets") }]);
  const holds = await check(done.file);
  expect(holds.ok && holds.holds.filter((h) => h.said.includes("behind a chart"))).toEqual([]);
  expect((await changed(done.file, [{ chart, trim: true }])).notes).toMatchObject([{ code: "nothing_to_change", line: chart }]);
  const none = await change(file, [{ chart: "nobody", trim: true }], BY);
  expect(none.ok ? "written" : none.refused).toMatchObject([{ edit: 0, code: "chart_unknown" }]);
});

test("the same goes for a chart in a Word file, and for all charts of a copy to send", async () => {
  const file = charted([{ title: "Fees", categories: ["Weston", "Per"], series: [{ name: "Fees", values: [3, 4] }], cells: { A6: "Weston", B6: "Weston asked for more" } }]);
  const r = await read(file);
  const id = r.ok && r.format === "word" ? (r.lines.flatMap((l) => l.charts)[0]?.id ?? "") : "";
  const named = await change(file, [{ chart: id, categories: ["Lowe", "Per"] }], BY);
  if (!named.ok) throw new Error(JSON.stringify(named.refused));
  expect([cellsOf(named.file)["A6"], cellsOf(named.file)["B6"], codes(named.notes)]).toEqual(["Lowe", "Weston asked for more", expect.arrayContaining(["in_chart_book"])]);
  const bare = { A2: "Weston", A3: "Per", B1: "Fees", B2: 3, B3: 4 };
  const trimmed = await change(file, [{ chart: id, trim: true }], { author: "Ann Teal", tracked: false });
  expect(trimmed.ok && [cellsOf(trimmed.file), trimmed.changes, codes(trimmed.notes)]).toEqual([bare, [], ["chart_trimmed"]]);
  const [copy, whole] = [await make({ as: "copy", of: file, changes: "accept" }), await make({ as: "copy", of: file, changes: "accept", keep: ["charts"] })];
  expect(copy.ok && cellsOf(copy.file)).toEqual(bare);
  expect(whole.ok && cellsOf(whole.file)["B6"]).toBe("Weston asked for more");
});
