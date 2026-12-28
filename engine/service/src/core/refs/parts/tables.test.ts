import { describe, expect, test } from "vitest";
import { partXml } from "../../opc/index.ts";
import {
  applied,
  book,
  deleteCols,
  deleteRows,
  inputAt,
  insertCols,
  insertRows,
  refusal,
  row,
  sheetData,
  type Book,
} from "../refs.fixture.ts";
import { AMOUNT, CT, DATA, NS, tableBook } from "./parts.fixture.ts";

const PART = "/xl/tables/table1.xml";
const A1 = (r: { top: number; left: number; bottom: number; right: number } | undefined): string =>
  r === undefined
    ? "none"
    : `${"ABCDEFG"[r.left - 1] ?? "?"}${r.top}:${"ABCDEFG"[r.right - 1] ?? "?"}${r.bottom}`;

function tablePart(b: Book): string {
  const r = partXml(b.doc, PART);
  if (r === undefined || !r.ok) throw new Error("no table part");
  return r.xml.text;
}
const table = (b: Book) => b.model.sheets[0]?.tables[0];
const filterRef = (b: Book): string | undefined =>
  /<autoFilter ref="([^"]+)"/u.exec(tablePart(b))?.[1];

describe("a table's rows", () => {
  test("a row inserted inside a table grows its ref and its filter, and fills its calculated column", async () => {
    const b = await applied(tableBook(), [insertRows(4)]);
    expect([A1(table(b)?.range), filterRef(b), inputAt(b, DATA, "D4")]).toEqual([
      "A1:D7",
      "A1:D7",
      `=${AMOUNT}`,
    ]);
  });

  test("a row inserted at its first data row takes the calculated column too", async () => {
    const b = await applied(tableBook(), [insertRows(2)]);
    expect([A1(table(b)?.range), inputAt(b, DATA, "D2"), inputAt(b, DATA, "A1")]).toEqual([
      "A1:D7",
      `=${AMOUNT}`,
      "Item",
    ]);
  });

  test("a row inserted above it moves the table and its filter whole", async () => {
    const b = await applied(tableBook(), [insertRows(1, 2)]);
    expect([A1(table(b)?.range), filterRef(b)]).toEqual(["A3:D8", "A3:D8"]);
  });

  test("a delete of some data rows shrinks it; of its header row or every data row refuses", async () => {
    const b = await applied(tableBook(), [deleteRows(3, 4, ["r3", "r4"])]);
    const header = await refusal(
      tableBook(),
      [deleteRows(1, 1, ["Item"])],
      "would_break_references",
    );
    const every = await refusal(
      tableBook({ rows: 2 }),
      [deleteRows(2, 3, ["r2", "r3"])],
      "would_break_references",
    );
    expect([A1(table(b)?.range), header.readers[0]?.formula, every.readers[0]?.formula]).toEqual([
      "A1:D4",
      "table T at A1:D6, its header row",
      "table T at A1:D3, every data row",
    ]);
  });

  test("a calculated column's plain reference moves by the anchored rule", async () => {
    const b = await applied(tableBook({ calc: "$F$1*T[[#This Row],[Qty]]" }), [insertRows(1)]);
    expect(table(b)?.columns[3]?.calculated).toBe("$F$2*T[[#This Row],[Qty]]");
  });

  test("a calculated column stays written for the first data row: rows inserted at it, inside, above, or it deleted", async () => {
    const calc = async (...ops: Parameters<typeof applied>[1]) =>
      table(await applied(tableBook({ calc: "B2*C2+$F$3" }), ops))?.columns[3]?.calculated;
    const got = [
      await calc(insertRows(2)),
      await calc(insertRows(2, 3)),
      await calc(insertRows(4)),
      await calc(insertRows(1)),
      await calc(deleteRows(2, 2, ["r2"])),
    ];
    expect(got).toEqual(["B2*C2+$F$4", "B2*C2+$F$6", "B2*C2+$F$3", "B3*C3+$F$4", "B2*C2+$F$2"]);
  });

  test("a row inserted at a headerless table's first row moves the table and fills no calculated cell above it", async () => {
    const data = [2, 3, 4].map((r) =>
      row(r, [
        [`A${r}`, `<v>${r}</v>`],
        [`B${r}`, `<f>A${r}*2</f><v>${r * 2}</v>`],
      ]),
    );
    const cols =
      '<tableColumn id="1" name="Qty"/><tableColumn id="2" name="Twice"><calculatedColumnFormula>H[[#This Row],[Qty]]*2</calculatedColumnFormula></tableColumn>';
    const headerless = book({
      sheets: [
        {
          name: "Data",
          body: `${sheetData(...data)}<tableParts count="1"><tablePart r:id="rT"/></tableParts>`,
          rels: [{ id: "rT", type: "table", target: "../tables/table1.xml" }],
        },
      ],
      parts: {
        "xl/tables/table1.xml": {
          contentType: `${CT}.spreadsheetml.table+xml`,
          text: `<table xmlns="${NS.sml}" id="1" name="H" displayName="H" ref="A2:B4" headerRowCount="0"><tableColumns count="2">${cols}</tableColumns></table>`,
        },
      },
    });
    const b = await applied(headerless, [insertRows(2)]);
    expect([A1(table(b)?.range), inputAt(b, DATA, "B2"), inputAt(b, DATA, "B3")]).toEqual([
      "A3:B5",
      null,
      "=A3*2",
    ]);
  });

  test("a row inserted at the first data row refuses when the calculated column, read from it, leaves the sheet", async () => {
    const r = await refusal(tableBook({ calc: "B1*2", rows: 1 }), [insertRows(2)], "would_break_references");
    expect(r.readers.map((x) => [x.at, x.formula])).toEqual([["table T", "=B1*2"]]);
  });

  test("a calculated column that reads the row above reads it still in the rows under one inserted at the first", async () => {
    const b = await applied(tableBook({ calc: "B1*2" }), [insertRows(2)]);
    expect([A1(table(b)?.range), /<calculatedColumnFormula>([^<]*)</u.exec(tablePart(b))?.[1]]).toEqual(["A1:D7", "B1*2"]);
  });
});

describe("a table's columns", () => {
  test("a column inserted inside it is named by its header, in the column list and the header cell, and the filter's id past it moves", async () => {
    const b = await applied(tableBook(), [insertCols(2, 1, { header: "Region" })]);
    expect([
      A1(table(b)?.range),
      table(b)?.columns.map((c) => [c.id, c.name]),
      inputAt(b, DATA, "B1"),
      /<tableColumns count="(\d+)"/u.exec(tablePart(b))?.[1],
      /<filterColumn colId="(\d+)"/u.exec(tablePart(b))?.[1],
    ]).toEqual([
      "A1:E6",
      [
        [1, "Item"],
        [5, "Region"],
        [2, "Qty"],
        [3, "Price"],
        [4, "Amount"],
      ],
      "Region",
      "5",
      "3",
    ]);
  });

  test("columns inserted with no header take the first free names, Column1 and on", async () => {
    const b = await applied(tableBook(), [insertCols(3, 2)]);
    expect([
      table(b)?.columns.map((c) => c.name),
      inputAt(b, DATA, "C1"),
      inputAt(b, DATA, "D1"),
    ]).toEqual([["Item", "Qty", "Column1", "Column2", "Price", "Amount"], "Column1", "Column2"]);
  });

  test("a header the table already has, in any case, refuses with duplicate_header", async () => {
    const r = await refusal(tableBook(), [insertCols(2, 1, { header: "qty" })], "duplicate_header");
    expect([r.table, r.names]).toEqual(["T", ["Item", "Qty", "Price", "Amount"]]);
  });

  test("a column deleted inside it leaves the list, and one a structured reference reads refuses", async () => {
    const b = await applied(tableBook(), [deleteCols(1, 1, ["Item"])]);
    const r = await refusal(tableBook(), [deleteCols(2, 2, ["Qty"])], "would_break_references");
    expect([
      A1(table(b)?.range),
      table(b)?.columns.map((c) => c.name),
      [...new Set(r.readers.map((x) => x.reads))],
      r.readers.length + r.more,
    ]).toEqual(["A1:C6", ["Qty", "Price", "Amount"], ["T[[#This Row],[Qty]]"], 6]);
  });
});
