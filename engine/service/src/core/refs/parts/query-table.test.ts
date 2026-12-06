// A table filled by a query table (ECMA-376 Part 1): Excel opens the file only when the query table's defined name
// reads exactly the table's range, so every change that moves the table moves the name with it.
import { describe, expect, test } from "vitest";
import { partXml } from "../../opc/index.ts";
import {
  applied,
  deleteRows,
  insertCols,
  insertRows,
  refusal,
  type Book,
} from "../refs.fixture.ts";
import { QUERY, queryBook } from "./parts.fixture.ts";

const textOf = (b: Book, part: string): string => {
  const r = partXml(b.doc, part);
  return r !== undefined && r.ok ? r.xml.text : "";
};
const tableRef = (b: Book): string | undefined =>
  /<table [^>]*ref="([^"]+)"/u.exec(textOf(b, "/xl/tables/table1.xml"))?.[1];
const queryNames = (b: Book): string[] =>
  [
    ...textOf(b, "/xl/workbook.xml").matchAll(
      new RegExp(`<definedName name="${QUERY}"[^>]*>([^<]*)</definedName>`, "gu"),
    ),
  ].map((m) => m[1] ?? "");

describe("a table a query table fills keeps its query table's name on its range", () => {
  test("rows added right after the data join the table, and both copies of the name take its new range", async () => {
    const b = await applied(queryBook(), [insertRows(7, 2)]);
    expect([tableRef(b), queryNames(b)]).toEqual([
      "A1:C8",
      ["'Master List'!$A$1:$C$8", "'Master List'!$A$1:$C$8"],
    ]);
  });
});

// Rows go in and out as in any table; columns, whose query fields nothing rewrites, are still refused.
describe("rows insert into and delete from a table a query table fills", () => {
  test("a row inserted between its data rows lands in the table, and the name grows with it", async () => {
    const b = await applied(queryBook(), [insertRows(4)]);
    expect([tableRef(b), queryNames(b)]).toEqual([
      "A1:C7",
      ["'Master List'!$A$1:$C$7", "'Master List'!$A$1:$C$7"],
    ]);
  });

  test("a data row deleted shrinks the table and the name together", async () => {
    const b = await applied(queryBook(), [deleteRows(3, 3, ["r3"])]);
    expect([tableRef(b), queryNames(b)]).toEqual([
      "A1:C5",
      ["'Master List'!$A$1:$C$5", "'Master List'!$A$1:$C$5"],
    ]);
  });

  test("a column inserted inside the table is refused next to the query table", async () => {
    const r = await refusal(queryBook(), [insertCols(2)], "kept_part_refers");
    expect([r.kind, r.occupies]).toEqual(["query_table", ["'Master List'!A1:C6"]]);
  });
});
