import { describe, expect, test } from "vitest";
import type { CellAt, SheetKey } from "@agentic-office/types";
import { affectedSet, graphOf, keyOf } from "./index.ts";
import { book, row, sheet, sheetData } from "./fixtures/calc.fixture.ts";

const S = 1 as SheetKey;
const at = (r: number, c: number): CellAt => ({ sheet: S, row: r, col: c });
const affected = (b: ReturnType<typeof sheet>, seeds: readonly CellAt[]): string[] =>
  affectedSet(b.model, graphOf(b.model), seeds).map(keyOf).toSorted();

describe("the affected set", () => {
  test("a set cell reaches the formulas that read it, and theirs, and nothing else", () => {
    const b = sheet([
      row(1, [
        ["A1", "<v>1</v>"],
        ["B1", "<f>A1*2</f><v>2</v>"],
        ["C1", "<f>B1+1</f><v>3</v>"],
        ["D1", "<f>Z9</f><v>0</v>"],
      ]),
    ]);
    expect(affected(b, [at(1, 1)])).toEqual(["1!A1", "1!B1", "1!C1"]);
  });

  test("an INDIRECT cell is always affected, and so is the cell that reads it", () => {
    // A1 is set, B1 is =INDIRECT("A1") and C1 is =B1*2: C1 is affected through B1.
    const b = sheet([
      row(1, [
        ["A1", "<v>1</v>"],
        ["B1", '<f>INDIRECT("A1")</f><v>1</v>'],
        ["C1", "<f>B1*2</f><v>2</v>"],
      ]),
      row(2, [["A2", "<v>5</v>"]]),
    ]);
    expect(affected(b, [at(2, 1)])).toEqual(["1!A2", "1!B1", "1!C1"]);
  });

  test("an affected spill brings its members, and a cell that reads a member", () => {
    const b = sheet([
      row(1, [
        ["A1", "<v>1</v>"],
        ["C1", '<f t="array" ref="C1:C2">A1:A2*2</f><v>2</v>', 'cm="1"'],
      ]),
      row(2, [
        ["A2", "<v>2</v>"],
        ["C2", "<v>4</v>"],
        ["D2", "<f>C2+1</f><v>5</v>"],
      ]),
    ]);
    expect(affected(b, [at(1, 1)])).toEqual(["1!A1", "1!C1", "1!C2", "1!D2"]);
  });

  test("a data table is affected through its input cell or its frame, and not otherwise", () => {
    const b = sheet([
      row(1, [["A1", "<v>1</v>"]]),
      row(2, [["B2", "<f>A1*10</f><v>10</v>"]]),
      row(3, [
        ["A3", "<v>1</v>"],
        ["B3", '<f t="dataTable" ref="B3:B4" dt2D="0" dtr="0" r1="A1"/><v>10</v>'],
      ]),
      row(4, [
        ["A4", "<v>2</v>"],
        ["B4", "<v>20</v>"],
      ]),
      row(9, [["C9", "<v>1</v>"]]),
    ]);
    expect([affected(b, [at(1, 1)]), affected(b, [at(4, 1)]), affected(b, [at(9, 3)])]).toEqual([
      ["1!A1", "1!B2", "1!B3", "1!B4"],
      ["1!A4", "1!B3", "1!B4"],
      ["1!C9"],
    ]);
  });

  test("a name and a table's structured reference are followed to the cells they read", () => {
    const table = `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:B3" totalsRowCount="0"><tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Cost"/></tableColumns></table>`;
    const b = book({
      sheets: [
        {
          name: "S",
          body: `${sheetData(
            row(1, [
              ["A1", "<v>0</v>", 't="s"'],
              ["B1", "<v>1</v>", 't="s"'],
            ]),
            row(2, [
              ["A2", "<v>2</v>", 't="s"'],
              ["B2", "<v>5</v>"],
              ["D2", "<f>SUM(T[Cost])</f><v>12</v>"],
            ]),
            row(3, [
              ["A3", "<v>3</v>", 't="s"'],
              ["B3", "<v>7</v>"],
              ["D3", "<f>Rate*2</f><v>2</v>"],
            ]),
            row(5, [["F5", "<v>1</v>"]]),
          )}<tableParts count="1"><tablePart r:id="rT"/></tableParts>`,
          rels: [{ id: "rT", type: "table", target: "../tables/table1.xml" }],
        },
      ],
      strings: ["Item", "Cost", "a", "b"],
      names: '<definedName name="Rate">S!$F$5</definedName>',
      parts: {
        "xl/tables/table1.xml": {
          contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
          text: table,
        },
      },
    });
    expect([affected(b, [at(3, 2)]), affected(b, [at(5, 6)])]).toEqual([
      ["1!B3", "1!D2"],
      ["1!D3", "1!F5"],
    ]);
  });
});
