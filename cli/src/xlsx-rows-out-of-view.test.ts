// SUBTOTAL over a list with rows out of view. Excel passes over the rows a filter hides whatever the function's number
// is, and with 101 to 111 over the rows hidden by hand too (Microsoft's page of SUBTOTAL); a save stores what it shows.
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";
import { formulasIn, type StoredFormulas } from "./testing/typed-formulas.ts";

afterEach(removeCopies);

const FILTER = '<autoFilter ref="A1:B7"/>';
const BREAM =
  '<autoFilter ref="A1:B7"><filterColumn colId="0"><filters><filter val="bream"/></filters></filterColumn></autoFilter>';

/** Fishes in A2:A7 and 1, 2, 4, 8, 16 and 32 of them in B2:B7, rows 3, 5 and 7 hidden, and what `set` adds. */
function leat(set: (s: XSheet) => void): Uint8Array {
  const s = new XSheet("Leat");
  s.line(1, 1, [{ v: "swum" }, { v: "tally" }]);
  ["bream", "tench", "bream", "tench", "bream", "roach"].forEach((swum, i) =>
    s.line(i + 2, 1, [{ v: swum }, { v: 2 ** i }]),
  );
  for (const row of [3, 5, 7]) s.hiddenRows.add(row);
  set(s);
  return writeXlsx({ title: "Leat", sheets: [s], names: [], date1904: false });
}

async function stored(book: Uint8Array, formulas: readonly string[]): Promise<StoredFormulas> {
  const file = written("Book.xlsx", book);
  await runAo(["open", file], { PATH: "" });
  return formulasIn(file, "Leat", formulas);
}

const byHand = (): Uint8Array => leat(() => {});
const filtered = (): Uint8Array => {
  const book = leat((s) => {
    s.autoFilter = "A1:B7";
  });
  return withPart(book, "xl/worksheets/sheet1.xml", FILTER, BREAM);
};
const table = (): Uint8Array => {
  const columns = [{ name: "swum" }, { name: "tally" }];
  const book = leat((s) => s.tables.push({ name: "Creel", ref: "A1:B7", columns, totals: false }));
  return withPart(book, "xl/tables/table1.xml", FILTER, BREAM);
};

const FORMULAS = [
  "SUBTOTAL(9,B2:B7)",
  "SUBTOTAL(109,B2:B7)",
  "SUBTOTAL(3,A2:A7)",
  "SUBTOTAL(103,A:A)",
  "SUBTOTAL(101,B2:B7)",
  "SUBTOTAL(110,B2:B7)",
  "SUBTOTAL(109,B3)",
  "SUBTOTAL(104,B2:B3,B6:B7)*2",
  "SUBTOTAL(6,A2:A7)",
  "SUM(B2:B7)",
];

describe("SUBTOTAL over a list with hidden rows", () => {
  it.each([
    ["by hand: 9 counts them, 109 does not", byHand, [63, 21, 6, 4, 7, 63, 0, 32, 0, 63]],
    ["by the sheet's filter: neither counts them", filtered, [21, 21, 3, 4, 7, 63, 0, 32, 0, 63]],
    ["by a table's filter: neither counts them", table, [21, 21, 3, 4, 7, 63, 0, 32, 0, 63]],
  ])("%s", async (_, book, values) => {
    expect((await stored(book(), FORMULAS)).values).toEqual(values);
  });

  it("over a table's column counts the rows its filter shows", async () => {
    const { values } = await stored(table(), ["SUBTOTAL(9,Creel[tally])", "SUBTOTAL(109,Creel[tally])"]);
    expect(values).toEqual([21, 21]);
  });

  it("over cells OFFSET gives is left for Excel, and the receipt says what to write", async () => {
    const { values, receipt } = await stored(byHand(), [
      'SUMPRODUCT(SUBTOTAL(103,OFFSET(A2,ROW(A2:A7)-ROW(A2),0))*(A2:A7="bream"))',
    ]);
    expect(values).toEqual([null]);
    expect(receipt).toContain("put =SUBTOTAL(103,A2) in each row of a column of its own");
  });
});

it("SUBTOTAL over a cell that rounds another SUBTOTAL is left for Excel, and over one that is a SUBTOTAL is not", async () => {
  const book = leat((s) => {
    s.hiddenRows.clear();
  });
  const { values, receipt } = await stored(book, [
    "SUBTOTAL(9,B2:B4)",
    "ROUND(SUBTOTAL(9,B5:B7),0)",
    "SUBTOTAL(9,B2:B4,E1)",
    "SUBTOTAL(9,B2:B4,E2)",
  ]);
  expect(values).toEqual([7, 56, 7, null]);
  expect(receipt).toContain("give that cell the SUBTOTAL alone");
});
