// Rule 6 on an Excel table: a row added right after the table's last data row joins it, before its totals row or with
// none, and every reference over exactly its data rows grows, however few they are: a table says itself which rows are
// its own. Not in arm wb-noclass, which follows Excel's rule.
import { describe, expect, test } from "vitest";
import { partXml } from "../../opc/index.ts";
import { applied, inputAt, insertRows, row, sheetData, type Book } from "../refs.fixture.ts";
import { AMOUNT, DATA, OTHER, tableBook } from "./parts.fixture.ts";

const sum = (rows: string): string =>
  sheetData(row(1, [["A1", `<f>SUM(Data!D${rows})</f><v>0</v>`]]));
const ref = (b: Book): string | undefined => {
  const r = partXml(b.doc, "/xl/tables/table1.xml");
  const text = r !== undefined && r.ok ? r.xml.text : "";
  return /<table [^>]*ref="([^"]+)"/u.exec(text)?.[1];
};
const filter = (b: Book): string | undefined => {
  const r = partXml(b.doc, "/xl/tables/table1.xml");
  const text = r !== undefined && r.ok ? r.xml.text : "";
  return /<autoFilter ref="([^"]+)"/u.exec(text)?.[1];
};

describe("rule 6 on an Excel table", () => {
  test("with no totals row, a row added right after the data joins the table, fills its calculated column, and a sum over the data rows grows", async () => {
    const b = await applied(tableBook({ other: sum("2:D6") }), [insertRows(7)]);
    expect([ref(b), filter(b), inputAt(b, DATA, "D7"), inputAt(b, OTHER, "A1")]).toEqual([
      "A1:D7",
      "A1:D7",
      `=${AMOUNT}`,
      "=SUM(Data!D2:D7)",
    ]);
  });

  test("with a totals row, a row added before it lies inside the table, and a sum over exactly the data rows grows too", async () => {
    const b = await applied(tableBook({ totals: true, other: sum("2:D6") }), [insertRows(7)]);
    expect([
      ref(b),
      filter(b),
      inputAt(b, DATA, "D7"),
      inputAt(b, DATA, "D8"),
      inputAt(b, OTHER, "A1"),
    ]).toEqual(["A1:D8", "A1:D7", `=${AMOUNT}`, "=SUBTOTAL(109,T[Amount])", "=SUM(Data!D2:D7)"]);
  });

  test("a table of two rows, which would be no sure list without its table, grows as any other", async () => {
    const b = await applied(tableBook({ rows: 2, other: sum("2:D3") }), [insertRows(4)]);
    expect([
      ref(b),
      inputAt(b, DATA, "D4"),
      inputAt(b, OTHER, "A1"),
      b.outcome.notes.filter((n) => n.note === "range_not_widened").map((n) => n.range),
    ]).toEqual(["A1:D4", `=${AMOUNT}`, "=SUM(Data!D2:D4)", []]);
  });

  test("arm wb-noclass follows Excel's rule: the table, its filter and the sum stay, and nothing fills", async () => {
    const b = await applied(tableBook({ other: sum("2:D6") }), [insertRows(7)], { classes: false });
    expect([ref(b), filter(b), inputAt(b, DATA, "D7"), inputAt(b, OTHER, "A1")]).toEqual([
      "A1:D6",
      "A1:D6",
      null,
      "=SUM(Data!D2:D6)",
    ]);
  });
});
