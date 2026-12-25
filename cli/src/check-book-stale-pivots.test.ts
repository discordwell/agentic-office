// ao check on a workbook whose pivot table shows the totals of before: a script changed the lines it counts, and Excel
// draws a pivot table anew only when somebody refreshes it or the file asks for that.
import { afterEach, expect, it } from "vitest";
import { bookBytes, row, sheetData, type BookSpec } from "../../engine/service/src/core/sml/fixtures/book.fixture.ts";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const CT = "application/vnd.openxmlformats-officedocument.spreadsheetml";

type Line = readonly [plot: string, crop: string, crates: number, remark: string];
const LINES: readonly Line[] = [
  ["Upper field", "Leeks", 41, "wet"],
  ["Upper field", "Beets", 28, ""],
  ["River strip", "Leeks", 36, ""],
  ["River strip", "Beets", 52, "late"],
  ["Walled plot", "Leeks", 17, ""],
];
const cells = (r: number, values: readonly (string | number)[]): string =>
  row(r, values.flatMap((v, k): [string, string, string?][] => (v === "" ? [] : [typeof v === "number" ? [`${"ABCD"[k]}${r}`, `<v>${v}</v>`] : [`${"ABCD"[k]}${r}`, `<is><t>${v}</t></is>`, 't="inlineStr"']])));
/** The crates of each plot, as the pivot table draws them for the first lines. */
const DRAWN: readonly (readonly [string, string | number])[] = [["Plot", "Sum of Crates"], ["River strip", 88], ["Upper field", 69], ["Walled plot", 17], ["Grand Total", 174]];

/** Sheet "Harvest" with a line a crop, and on "By plot" a pivot table that adds up the crates of Harvest!A1:D`last`, drawn from row `top` on. */
const harvest = (lines: readonly Line[], { last = 6, onOpen = false, drawn = DRAWN, top = 3 } = {}): BookSpec => ({
  sheets: [
    { name: "Harvest", body: sheetData(cells(1, ["Plot", "Crop", "Crates", "Remark"]), ...lines.map((l, k) => cells(k + 2, l))) },
    { name: "By plot", body: sheetData(...drawn.map((l, k) => cells(k + top, l))), rels: [{ id: "rIdP", type: "pivotTable", target: "../pivotTables/pivotTable1.xml" }] },
  ],
  bookRels: [{ id: "rIdCache", type: "pivotCacheDefinition", target: "pivotCache/pivotCacheDefinition1.xml" }],
  parts: {
    "xl/pivotTables/pivotTable1.xml": {
      contentType: `${CT}.pivotTable+xml`,
      text: `<pivotTableDefinition xmlns="${SML}" name="Crates" cacheId="1"><location ref="A3:B7" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="4"><pivotField axis="axisRow" showAll="0"/><pivotField showAll="0"/><pivotField dataField="1" showAll="0"/><pivotField showAll="0"/></pivotFields></pivotTableDefinition>`,
      rels: [{ id: "rId1", type: "pivotCacheDefinition", target: "../pivotCache/pivotCacheDefinition1.xml" }],
    },
    "xl/pivotCache/pivotCacheDefinition1.xml": {
      contentType: `${CT}.pivotCacheDefinition+xml`,
      text: `<pivotCacheDefinition xmlns="${SML}"${onOpen ? ' refreshOnLoad="1"' : ""}><cacheSource type="worksheet"><worksheetSource ref="A1:D${last}" sheet="Harvest"/></cacheSource><cacheFields count="4">${["Plot", "Crop", "Crates", "Remark"].map((n) => `<cacheField name="${n}"><sharedItems/></cacheField>`).join("")}</cacheFields></pivotCacheDefinition>`,
    },
  },
});

async function pivotLines(now: BookSpec): Promise<string[]> {
  const { text } = await runAo(["check", written("Now.xlsx", bookBytes(now)), "--against", written("Was.xlsx", bookBytes(harvest(LINES)))], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- the pivot table"));
}
const AT = '- the pivot table "Crates" on sheet "By plot": ';
const PIVOT = 'p = next(p for p in wb["By plot"]._pivots if p.name == "Crates")';
const changed = (k: number, line: Partial<Record<2 | 3, string | number>>): Line[] => LINES.map((l, i) => (i === k ? (Object.assign([...l], line) as unknown as Line) : l));

it("names a pivot table that shows the totals of before once a line it counts changed or went", async () => {
  const refresh = `Let Excel refresh it as it opens the file (openpyxl: ${PIVOT}; p.cache.refreshOnLoad = True), and say in your reply that it shows the old figures until then.`;
  expect(await pivotLines(harvest(changed(2, { 2: 63 })))).toEqual([
    `${AT}it shows what it showed before, and 1 line of its source is new or changed: Excel draws it anew only when it is refreshed. ${refresh}`,
  ]);
  expect(await pivotLines(harvest(LINES.slice(0, 4), { last: 5 }))).toEqual([
    `${AT}it shows what it showed before, and 1 line that it counts is gone from its source: Excel draws it anew only when it is refreshed. ${refresh}`,
  ]);
});

it("asks for the lines written on under its source too, also where Excel is to refresh it", async () => {
  const grown: readonly Line[] = [...LINES, ["Orchard", "Leeks", 23, ""], ["Orchard", "Beets", 31, ""]];
  expect(await pivotLines(harvest(grown))).toEqual([
    `${AT}it shows what it showed before, and 2 lines of its source are new or changed: Excel draws it anew only when it is refreshed; its source is still Harvest!A1:D6, and its lines are A1:D8 now. Let Excel refresh it as it opens the file and set its source to A1:D8 (openpyxl: ${PIVOT}; p.cache.refreshOnLoad = True; p.cache.cacheSource.worksheetSource.ref = "A1:D8"), and say in your reply that it shows the old figures until then.`,
  ]);
  expect(await pivotLines(harvest(grown, { onOpen: true }))).toEqual([
    `${AT}its source is still Harvest!A1:D6, and its lines are A1:D8 now, so that a refresh counts others. Set its source to A1:D8 (openpyxl: ${PIVOT}; p.cache.cacheSource.worksheetSource.ref = "A1:D8").`,
  ]);
  expect(await pivotLines(harvest(grown, { last: 8, onOpen: true }))).toEqual([]);
});

it("names a pivot table whose cells moved and whose place did not", async () => {
  expect(await pivotLines(harvest(LINES, { top: 5 }))).toEqual([
    `${AT}rows moved, and its place is still A3:B7, where its cells are A5:B9 now, so that a refresh draws it over others. Set its place to A5:B9 (openpyxl: ${PIVOT}; p.location.ref = "A5:B9").`,
  ]);
});

it("names a column that a pivot table still shows and that its source has no more", async () => {
  const { sheets: [, ...rest], ...book } = harvest(LINES);
  const without = sheetData(cells(1, ["Plot", "Crop", "Remark"]), ...LINES.map(([plot, crop, , remark], k) => cells(k + 2, [plot, crop, remark])));
  expect(await pivotLines({ ...book, sheets: [{ name: "Harvest", body: without }, ...rest] })).toEqual([
    `${AT}it still shows what it made of the column "Crates", which is gone from its source. Take that column out of the pivot table too, or say in your reply that it shows the old figures.`,
  ]);
});

it("says nothing where the change is none of the pivot's, its lines were sorted, or it was drawn anew", async () => {
  expect(await pivotLines(harvest(LINES))).toEqual([]);
  expect(await pivotLines(harvest(changed(1, { 3: "bolted" })))).toEqual([]);
  expect(await pivotLines(harvest(LINES.toSorted((a, b) => a[2] - b[2])))).toEqual([]);
  const drawn = DRAWN.map(([name, n]): readonly [string, string | number] => [name, n === 88 ? 115 : n === 174 ? 201 : n]);
  expect(await pivotLines(harvest(changed(2, { 2: 63 }), { drawn }))).toEqual([]);
});
