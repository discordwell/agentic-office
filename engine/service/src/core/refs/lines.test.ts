import { describe, expect, test } from "vitest";
import { applied, deleteRows, inputAt, insertRows, items, ITEMS, NOTES, partText, refusal, row } from "./refs.fixture.ts";

describe("row inserts and deletes", () => {
  test("rows on lines of their own, with room and a comment between them, are renumbered and read what they read", async () => {
    const said = row(11, [["H11", "<f>COUNTA(A2:A6)</f><v>5</v>"]]);
    const notes = `<sheetData>\n  ${row(1, [["A1", "<f>Items!A5</f><v>0</v>"]])}\n  <!-- by hand -->\n  ${row(3, [["A3", "<f>SUM(Items!D2:D6)</f><v>0</v>"]])}\n</sheetData>`;
    const b = await applied(items({ more: ["\n  <!-- counted -->\n  ", said, "\n"], notes }), [insertRows(4)]);
    expect(inputAt(b, ITEMS, "H12")).toBe("=COUNTA(A2:A7)");
    expect([inputAt(b, NOTES, "A1"), inputAt(b, NOTES, "A3")]).toEqual(["=Items!A6", "=SUM(Items!D2:D7)"]);
  });

  test("a shared group wholly past the line moves whole and keeps its sharing", async () => {
    const b = await applied(items(), [insertRows(1)]);
    expect(partText(b, ITEMS)).toContain('ref="D3:D7"');
    expect([inputAt(b, ITEMS, "D3"), inputAt(b, ITEMS, "D7"), inputAt(b, ITEMS, "D8")]).toEqual([
      "=B3*C3",
      "=B7*C7",
      "=SUM(D3:D7)",
    ]);
  });

  test("a delete whose label is not the row's is refused, naming the row that holds it", async () => {
    const r = await refusal(items(), [deleteRows(3, 3, ["x5"])], "expected_value_mismatch");
    expect([r.label, r.holders.map((h) => h.at)]).toEqual(["x3", ["5:5"]]);
  });
});

describe("rules, merges and the sheet's other ranges", () => {
  test("a validation range moves and a merge left one cell wide and tall goes", async () => {
    const tail =
      '<mergeCells count="2"><mergeCell ref="A9:B9"/><mergeCell ref="E3:E4"/></mergeCells>' +
      '<dataValidations count="1"><dataValidation type="whole" sqref="B2:B6"><formula1>0</formula1></dataValidation></dataValidations>';
    const b = await applied(items({ tail }), [deleteRows(4, 4, ["x4"])]);
    const s = b.model.sheets[0];
    expect([
      s?.merges.map((m) => `${m.top},${m.left}:${m.bottom},${m.right}`),
      s?.validations[0]?.at[0],
    ]).toEqual([["8,1:8,2"], { sheet: ITEMS, top: 2, left: 2, bottom: 5, right: 2 }]);
  });
});

describe("several line items in one batch", () => {
  test("each item names its base line: the lower one runs last, so a row added at the end and a row deleted both land", async () => {
    const b = await applied(items(), [
      insertRows(7, 1, { values: [{ 1: "x9", 2: 9, 3: 90 }] }),
      deleteRows(3, 3, ["x3"]),
    ]);
    expect([
      inputAt(b, ITEMS, "A3"),
      inputAt(b, ITEMS, "A6"),
      inputAt(b, ITEMS, "D6"),
      inputAt(b, ITEMS, "D7"),
    ]).toEqual(["x4", "x9", "=B6*C6", "=SUM(D2:D6)"]);
  });

  test("two deletes over one line are refused before either is applied", async () => {
    const r = await refusal(
      items(),
      [deleteRows(3, 4, ["x3", "x4"]), deleteRows(4, 4, ["x4"])],
      "invalid_input",
    );
    expect(r.issues[0]?.problem).toContain("overlap");
  });
});

describe("what refuses a line op", () => {
  test("a data table whose input cell is deleted refuses the delete", async () => {
    const more = [
      row(9, [["F9", '<f t="dataTable" ref="F9:F10" dt2D="0" dtr="0" r1="B2"/><v>1</v>']]),
      row(10, [["F10", "<v>2</v>"]]),
    ];
    const r = await refusal(items({ more }), [deleteRows(2, 2, ["x2"])], "would_break_references");
    expect(r.readers.map((x) => x.reads)).toContain("Items!B2");
  });

  test("a rule formula the tokenizer cannot read on the sheet refuses the op, so its range never moves alone", async () => {
    const tail =
      '<conditionalFormatting sqref="D2:D6"><cfRule type="expression" priority="1" dxfId="0"><formula>SUM(D2:D4</formula></cfRule></conditionalFormatting>';
    const r = await refusal(items({ tail }), [insertRows(2)], "formula_unparsed");
    expect(r.cells).toEqual(["conditional format Items!D2:D6"]);
  });
});

describe("a value an insert sends for a formula column", () => {
  test("the refusal offers the insert without that value, and the departure set on the draft the insert makes", async () => {
    const r = await refusal(
      items(),
      [insertRows(4, 1, { values: [{ 1: "x9", 2: 9, 4: 77 }] })],
      "formula_column",
    );
    expect(r.options).toEqual([
      {
        tool: "sheet.insert",
        input: {
          base: 0,
          sheet: "Items",
          rows: { before: 4, count: 1, values: [{ A: "x9", B: 9 }] },
        },
      },
      {
        tool: "sheet.set",
        input: {
          base: 1,
          sheet: "Items",
          cells: [{ at: "D4", expect: "=B4*C4", value: 77, departure: true }],
        },
      },
    ]);
  });
});
