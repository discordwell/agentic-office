// A name taken out of every cell of a workbook may stay in its stores: the pivot table's copy of its rows, the copy of
// another workbook's cells beside a link, the list of strings, a drop-down that repeats the column of names. ao check
// names each with what takes it out, where it is a person's or stood on a sheet that went as a whole, and says nothing
// of goods that left a list, nor of a list whose words are choices.
import { afterEach, expect, it } from "vitest";
import { bookBytes, row, sheetData, type BookSpec } from "../../engine/service/src/core/sml/fixtures/book.fixture.ts";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const CT = "application/vnd.openxmlformats-officedocument.spreadsheetml";
const ALL = ["Maud Quillfern", "Owen Trask", "Petra Sandoe"];
const REST = ALL.slice(1);
/** Cells one under the other in column A, the first a heading. */
const column = (heading: string, words: readonly string[]): string =>
  sheetData(...[heading, ...words].map((w, i) => row(i + 1, [[`A${i + 1}`, `<is><t>${w}</t></is>`, 't="inlineStr"']])));
const listOf = (words: readonly string[]): string =>
  `<dataValidations count="1"><dataValidation type="list" sqref="B2:B9"><formula1>"${words.join(",")}"</formula1></dataValidation></dataValidations>`;

/** A workbook whose sheet "Staff" holds `names`, with a pivot table on "Days" whose store holds everybody. */
const pivoted = (names: readonly string[]): BookSpec => ({
  sheets: [
    { name: "Staff", body: column("Employee", names) },
    { name: "Days", body: sheetData(), rels: [{ id: "rIdP", type: "pivotTable", target: "../pivotTables/pivotTable1.xml" }] },
  ],
  bookRels: [{ id: "rIdCache", type: "pivotCacheDefinition", target: "pivotCache/pivotCacheDefinition1.xml" }],
  parts: {
    "xl/pivotTables/pivotTable1.xml": {
      contentType: `${CT}.pivotTable+xml`,
      text: `<pivotTableDefinition xmlns="${SML}" name="P" cacheId="1"><location ref="A3:B7" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/></pivotTableDefinition>`,
      rels: [{ id: "rId1", type: "pivotCacheDefinition", target: "../pivotCache/pivotCacheDefinition1.xml" }],
    },
    "xl/pivotCache/pivotCacheDefinition1.xml": {
      contentType: `${CT}.pivotCacheDefinition+xml`,
      text: `<pivotCacheDefinition xmlns="${SML}"><cacheSource type="worksheet"><worksheetSource ref="A1:A3" sheet="Staff"/></cacheSource><cacheFields count="1"><cacheField name="Name"><sharedItems count="3">${ALL.map((w) => `<s v="${w}"/>`).join("")}</sharedItems></cacheField></cacheFields></pivotCacheDefinition>`,
    },
  },
});
/** A workbook of names in "Staff" and a drop-down of `offered` on "Shifts". */
const listed = (names: readonly string[], offered: readonly string[]): BookSpec => ({
  sheets: [{ name: "Staff", body: column("Employee", names) }, { name: "Shifts", body: `${sheetData()}${listOf(offered)}` }],
});

async function left(now: BookSpec, was: BookSpec): Promise<string[]> {
  const { text } = await runAo(["check", written("Now.xlsx", bookBytes(now)), "--against", written("Was.xlsx", bookBytes(was))], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && /still (?:stores|offers)/u.test(l));
}

it("names a person deleted from the rows of a pivot table, whose own copy still holds the name", async () => {
  expect(await left(pivoted(REST), pivoted(ALL))).toEqual([
    expect.stringMatching(/^- the pivot table on sheet "Days": it still stores "Maud Quillfern".*`names = \("Maud Quillfern",\)`.*refreshOnLoad = True`, then save\)\.$/u),
  ]);
  expect(await left(pivoted(ALL), pivoted(ALL))).toEqual([]);
});

it("names a person deleted from a column that a typed-out drop-down repeats, and not a choice nobody has now", async () => {
  expect(await left(listed(REST, ALL), listed(ALL, ALL))).toEqual([
    expect.stringMatching(/^- sheet "Shifts", B2:B9: its drop-down still offers "Maud Quillfern".*"Owen Trask,Petra Sandoe"/u),
  ]);
  const states = ["Open", "Waiting", "Closed"];
  expect(await left(listed(["Open", "Open", "Closed"], states), listed(["Open", "Open", "Waiting"], states))).toEqual([]);
});

/** A workbook whose cells name their words by the number in its list of strings, on "List" and, with `inner`, on "Inner". */
function numbered(strings: readonly string[], list: readonly number[], inner?: readonly number[]): BookSpec {
  const body = (at: readonly number[]): string => sheetData(...at.map((n, i) => row(i + 1, [[`A${i + 1}`, `<v>${n}</v>`, 't="s"']])));
  return { strings, sheets: [{ name: "List", body: body(list) }, ...(inner === undefined ? [] : [{ name: "Inner", body: body(inner) }])] };
}
async function inStrings(now: BookSpec, was: BookSpec): Promise<string[]> {
  const { text } = await runAo(["check", written("Now.xlsx", bookBytes(now)), "--against", written("Was.xlsx", bookBytes(was))], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("still in its list of strings")).map((l) => l.replace(/ (?:is|are) in no cell now.*$/u, ""));
}

it("says nothing of goods taken off a price list, and names a client and all that a sheet held which is gone", async () => {
  const goods = ["Item", "Butter, 250 g", "Pickled plums, jar", "Quince Jelly", "Pear Syrup"];
  expect(await inStrings(numbered(goods, [0, 1, 4]), numbered(goods, [0, 1, 2, 3, 4]))).toEqual([]);
  const clients = ["Client", "Sandoe & Trask Ltd", "Quillfern Sails", "Trask Brothers"];
  expect(await inStrings(numbered(clients, [0, 2, 3]), numbered(clients, [0, 1, 2, 3]))).toEqual(['- the file: "Sandoe & Trask Ltd"']);
  const budget = ["Line", "Rooms", "Travel", "Reserve for the roof", "Overrun of last year"];
  expect(await inStrings(numbered(budget, [0, 1, 2]), numbered(budget, [0, 1, 2], [3, 4]))).toEqual(['- the file: "Reserve for the roof" and "Overrun of last year"']);
});

it("names all that a sheet held which is gone, words with figures too, however few they are, and each by its number", async () => {
  const staff = ["Post", "Family worker (24,300 a year)", "Tutor, 7 months", "020 7946 0018", ...Array.from({ length: 30 }, (_, k) => `Post ${k + 1} of the north yard`)];
  const strings = ["Line", "Rooms", "Travel", ...staff];
  const told = async (now: BookSpec, was: BookSpec): Promise<string> => {
    const { text } = await runAo(["check", written("Now.xlsx", bookBytes(now)), "--against", written("Was.xlsx", bookBytes(was))], { PATH: "" });
    return text.split("\n").find((l) => l.includes("still in its list of strings")) ?? "";
  };
  const was = numbered(strings, [0, 1, 2], staff.map((_, k) => k + 3));
  expect(await told(numbered(strings, [0, 1, 2]), was)).toMatch(/^- the file: "Post", "Family worker \(24,300 a year\)", "Tutor, 7 months" and 31 more are in no cell now.* number 3 to 36 counted from 0,/u);
  const few = [...strings.slice(0, 5), "Paper", "Ink", "Glue", "Post box"];
  expect(await told({ ...numbered(few, [0, 1, 2, 5, 6, 7, 8]) }, was)).toMatch(/^- the file: "Family worker \(24,300 a year\)" is in no cell now.* number 4 counted from 0,/u);
});
