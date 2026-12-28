import { describe, expect, test } from "vitest";
import {
  applied,
  cachedAt,
  deleteCols,
  deleteRows,
  inputAt,
  insertCols,
  insertRows,
  items,
  ITEMS,
  NOTES,
  num,
  partText,
  refusal,
  row,
  scripted,
  sheetData,
} from "./refs.fixture.ts";

describe("row inserts and deletes", () => {
  test("a row inserted inside a list moves the rows below, grows the total and fills the new row from its group", async () => {
    const b = await applied(items(), [insertRows(4)]);
    expect(inputAt(b, ITEMS, "A5")).toBe("x4");
    expect(inputAt(b, ITEMS, "D8")).toBe("=SUM(D2:D7)");
    expect(inputAt(b, ITEMS, "D4")).toBe("=B4*C4");
    expect(inputAt(b, ITEMS, "D5")).toBe("=B5*C5");
    expect(b.model.sheets[0]?.cells.get(4, 3)?.xf).toBe(1);
  });

  test("rows on lines of their own, with room and a comment between them, are renumbered and read what they read", async () => {
    const said = row(11, [["H11", "<f>COUNTA(A2:A6)</f><v>5</v>"]]);
    const notes = `<sheetData>\n  ${row(1, [["A1", "<f>Items!A5</f><v>0</v>"]])}\n  <!-- by hand -->\n  ${row(3, [["A3", "<f>SUM(Items!D2:D6)</f><v>0</v>"]])}\n</sheetData>`;
    const b = await applied(items({ more: ["\n  <!-- counted -->\n  ", said, "\n"], notes }), [insertRows(4)]);
    expect(inputAt(b, ITEMS, "H12")).toBe("=COUNTA(A2:A7)");
    expect([inputAt(b, NOTES, "A1"), inputAt(b, NOTES, "A3")]).toEqual(["=Items!A6", "=SUM(Items!D2:D7)"]);
  });

  test("a shared group the insert cuts is expanded, each member keeping what it read", async () => {
    const b = await applied(items(), [insertRows(4)]);
    const text = partText(b, ITEMS);
    expect(text.includes('t="shared"')).toBe(false);
    expect([inputAt(b, ITEMS, "D2"), inputAt(b, ITEMS, "D3"), inputAt(b, ITEMS, "D7")]).toEqual([
      "=B2*C2",
      "=B3*C3",
      "=B7*C7",
    ]);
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

  test("a row deleted shrinks the total and takes its cells", async () => {
    const b = await applied(items(), [deleteRows(3, 3, ["x3"])]);
    expect([inputAt(b, ITEMS, "A3"), inputAt(b, ITEMS, "D6")]).toEqual(["x4", "=SUM(D2:D5)"]);
  });

  test("a delete whose label is not the row's is refused, naming the row that holds it", async () => {
    const r = await refusal(items(), [deleteRows(3, 3, ["x5"])], "expected_value_mismatch");
    expect([r.label, r.holders.map((h) => h.at)]).toEqual(["x3", ["5:5"]]);
  });

  test("a formula that reads only deleted cells refuses the delete before anything is written", async () => {
    const notes = sheetData(row(1, [["A1", "<f>Items!B3*2</f><v>6</v>"]]));
    const r = await refusal(items({ notes }), [deleteRows(3, 3, ["x3"])], "would_break_references");
    expect(r.readers.map((x) => [x.at, x.reads])).toEqual([["Notes!A1", "Items!B3"]]);
  });

  test("another sheet's formula moves with the rows it reads", async () => {
    const notes = sheetData(row(1, [["A1", "<f>SUM(Items!D2:D6)+Items!B6</f><v>0</v>"]]));
    const b = await applied(items({ notes }), [insertRows(3, 2)]);
    expect(inputAt(b, NOTES, "A1")).toBe("=SUM(Items!D2:D8)+Items!B8");
  });

  test("a defined name moves with its cells, and a print area grows with an insert inside it", async () => {
    const names =
      '<definedName name="Qty">Items!$B$2:$B$6</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">Items!$A$1:$D$7</definedName>';
    const b = await applied(items({ names }), [insertRows(4)]);
    expect(b.model.names.map((n) => [n.name, n.formula])).toEqual([
      ["Qty", "Items!$B$2:$B$7"],
      ["_xlnm.Print_Area", "Items!$A$1:$D$8"],
    ]);
  });
});

describe("rules, merges and the sheet's other ranges", () => {
  const cf =
    '<conditionalFormatting sqref="D2:D6"><cfRule type="expression" priority="1" dxfId="0"><formula>D2&gt;100</formula></cfRule></conditionalFormatting>';

  test("deleting a rule's first row keeps its formula anchored on the cell that becomes its first", async () => {
    const b = await applied(items({ tail: cf }), [deleteRows(2, 2, ["x2"])]);
    expect(
      b.model.sheets[0]?.conditional.map((c) => [
        c.at.map((a) => `${a.top}:${a.bottom}`),
        c.rules[0]?.formulas,
      ]),
    ).toEqual([[["2:5"], ["D2>100"]]]);
  });

  test("a rule whose every cell is deleted goes with them and the receipt lists it", async () => {
    const one =
      '<conditionalFormatting sqref="B3"><cfRule type="expression" priority="1" dxfId="0"><formula>B3&gt;1</formula></cfRule></conditionalFormatting>';
    const b = await applied(items({ tail: one }), [deleteRows(3, 3, ["x3"])]);
    expect([b.model.sheets[0]?.conditional.length, b.outcome.structure[0]?.removed]).toEqual([
      0,
      ["conditional format B3"],
    ]);
  });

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

  const scale =
    '<conditionalFormatting sqref="D2:D6"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="num" val="$B$2"/><cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FF63BE7B"/></colorScale></cfRule></conditionalFormatting>';

  test("a color scale's threshold that reads a cell moves with that cell", async () => {
    const text = partText(await applied(items({ tail: scale }), [insertRows(1)]), ITEMS);
    expect([text.includes('sqref="D3:D7"'), text.includes('val="$B$3"')]).toEqual([true, true]);
  });

  test("a delete of the cell a threshold reads refuses, as a rule formula's would", async () => {
    const r = await refusal(
      items({ tail: scale }),
      [deleteRows(2, 2, ["x2"])],
      "would_break_references",
    );
    expect(r.readers.map((x) => x.reads)).toEqual(["Items!$B$2"]);
  });

  test("a rule over whole columns moves with its column and keeps that form", async () => {
    const tail =
      '<conditionalFormatting sqref="B:B"><cfRule type="expression" priority="1" dxfId="0"><formula>B1&gt;3</formula></cfRule></conditionalFormatting>';
    const text = partText(await applied(items({ tail }), [insertCols(1)]), ITEMS);
    expect([text.includes('sqref="C:C"'), text.includes("<formula>C1&gt;3</formula>")]).toEqual([
      true,
      true,
    ]);
  });

  test("a validation over whole rows moves with its rows and keeps that form", async () => {
    const tail =
      '<dataValidations count="1"><dataValidation type="whole" sqref="3:5"><formula1>0</formula1></dataValidation></dataValidations>';
    const text = partText(await applied(items({ tail }), [insertRows(2)]), ITEMS);
    expect(text.includes('sqref="4:6"')).toBe(true);
  });

  test("a rule whose range reads as no range refuses the op rather than stay on the old lines", async () => {
    const tail =
      '<conditionalFormatting sqref="D2:D6:D9"><cfRule type="expression" priority="1" dxfId="0"><formula>D2&gt;1</formula></cfRule></conditionalFormatting>';
    const r = await refusal(items({ tail }), [insertRows(2)], "formula_unparsed");
    expect(r.cells).toEqual(["conditional format Items!D2:D6:D9"]);
  });

  test("a merge whose ref reads as no range refuses the op, naming the merge", async () => {
    const tail = '<mergeCells count="1"><mergeCell ref="B2:B3:B4"/></mergeCells>';
    const r = await refusal(items({ tail }), [insertRows(2)], "formula_unparsed");
    expect(r.cells).toEqual(["merge Items!B2:B3:B4"]);
  });

  test("a protected range over whole columns moves with its column and keeps that form", async () => {
    const tail = '<protectedRanges><protectedRange name="p" sqref="B:B"/></protectedRanges>';
    const text = partText(await applied(items({ tail }), [insertCols(1)]), ITEMS);
    expect(text).toContain('sqref="C:C"');
  });

  test("the first cell under a frozen pane stays right under it, and the selection moves with its rows", async () => {
    const head =
      '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" state="frozen"/><selection activeCell="B4" sqref="B4"/></sheetView></sheetViews>';
    const b = await applied(items({ head }), [insertRows(2)]);
    expect(partText(b, ITEMS)).toContain('ySplit="1" topLeftCell="A2"');
    expect(partText(b, ITEMS)).toContain('activeCell="B5" sqref="B5"');
  });
});

describe("column inserts and deletes", () => {
  test("a column inserted moves the cells right of it and every formula that reads them", async () => {
    const notes = sheetData(row(1, [["A1", "<f>SUM(Items!D2:D6)</f><v>0</v>"]]));
    const b = await applied(items({ notes }), [insertCols(2)]);
    expect([inputAt(b, ITEMS, "C2"), inputAt(b, ITEMS, "E7"), inputAt(b, NOTES, "A1")]).toEqual([
      2,
      "=SUM(E2:E6)",
      "=SUM(Items!E2:E6)",
    ]);
  });

  test("a column deleted takes its cells and shrinks a range over it", async () => {
    const notes = sheetData(row(1, [["A1", "<f>COUNTA(Items!A2:B6)</f><v>0</v>"]]));
    const b = await applied(items({ notes }), [deleteCols(1, 1, ["Item"])]);
    expect([inputAt(b, NOTES, "A1"), inputAt(b, ITEMS, "C3"), inputAt(b, ITEMS, "A2")]).toEqual([
      "=COUNTA(Items!A2:A6)",
      "=A3*B3",
      2,
    ]);
  });

  test("a column delete that would leave #REF! in a formula refuses", async () => {
    const r = await refusal(items(), [deleteCols(3, 3, ["Price"])], "would_break_references");
    expect(r.readers[0]?.reads).toBe("Items!C2");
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

describe("what a line op recalculates", () => {
  const names = '<definedName name="Qty">Items!$B$2:$B$6</definedName>';

  test("a delete recalculates each formula that read a deleted cell, through a whole column or a name too", async () => {
    const notes = sheetData(
      row(1, [["A1", "<f>SUM(Items!B:B)</f><v>20</v>"]]),
      row(2, [["A2", "<f>SUM(Items!B2:B6)</f><v>20</v>"]]),
      row(3, [["A3", "<f>SUM(Qty)</f><v>20</v>"]]),
    );
    const calculator = scripted({ "2!A1": num(17), "2!A2": num(17), "2!A3": num(17) });
    const b = await applied(items({ notes, names }), [deleteRows(3, 3, ["x3"])], { calculator });
    expect(["A1", "A2", "A3"].map((r) => cachedAt(b, NOTES, r))).toEqual([17, 17, 17]);
  });

  test("an insert inside the rows a lookup reads recalculates it, through a whole column or a name too", async () => {
    const notes = sheetData(
      row(1, [["A1", "<f>MATCH(5,Items!B:B,0)</f><v>5</v>"]]),
      row(2, [["A2", "<f>MATCH(5,Qty,0)</f><v>4</v>"]]),
    );
    const calculator = scripted({ "2!A1": num(6), "2!A2": num(5) });
    const b = await applied(items({ notes, names }), [insertRows(3)], { calculator });
    expect(["A1", "A2"].map((r) => cachedAt(b, NOTES, r))).toEqual([6, 5]);
  });
});

describe("shared groups under rule 6", () => {
  /** Notes!A1:A<last>, one shared group whose master is `formula`. */
  const group = (formula: string, last: number): string =>
    sheetData(
      row(1, [["A1", `<f t="shared" ref="A1:A${last}" si="0">${formula}</f><v>0</v>`]]),
      ...Array.from({ length: last - 1 }, (_, i) =>
        row(i + 2, [[`A${i + 2}`, '<f t="shared" si="0"/><v>0</v>']]),
      ),
    );

  test("a group whose master grows and whose later members read past the line is expanded, each member shifted as its own", async () => {
    const b = await applied(items({ notes: group("SUM(Items!B2:B6)", 7) }), [insertRows(7)]);
    expect(["A1", "A2", "A6", "A7"].map((r) => inputAt(b, NOTES, r))).toEqual([
      "=SUM(Items!B2:B7)",
      "=SUM(Items!B3:B8)",
      "=SUM(Items!B8:B12)",
      "=SUM(Items!B9:B13)",
    ]);
  });

  test("a group whose every member grows alike stays shared, and each member reads the grown rows", async () => {
    const b = await applied(items({ notes: group("SUM(Items!$B$2:$B$6)", 3) }), [insertRows(7)]);
    expect(partText(b, NOTES)).toContain('t="shared"');
    expect(["A1", "A2", "A3"].map((r) => inputAt(b, NOTES, r))).toEqual([
      "=SUM(Items!$B$2:$B$7)",
      "=SUM(Items!$B$2:$B$7)",
      "=SUM(Items!$B$2:$B$7)",
    ]);
  });
});

describe("what refuses a line op", () => {
  test("an array the line cuts refuses the insert", async () => {
    const more = [
      row(9, [["F9", '<f t="array" ref="F9:F11">B2:B4*2</f><v>4</v>']]),
      row(10, [["F10", "<v>6</v>"]]),
      row(11, [["F11", "<v>8</v>"]]),
    ];
    const r = await refusal(items({ more }), [insertRows(10)], "would_split_array");
    expect(r.array).toBe("Items!F9:F11");
  });

  test("a data table whose input cell is deleted refuses the delete", async () => {
    const more = [
      row(9, [["F9", '<f t="dataTable" ref="F9:F10" dt2D="0" dtr="0" r1="B2"/><v>1</v>']]),
      row(10, [["F10", "<v>2</v>"]]),
    ];
    const r = await refusal(items({ more }), [deleteRows(2, 2, ["x2"])], "would_break_references");
    expect(r.readers.map((x) => x.reads)).toContain("Items!B2");
  });

  test("a 3D reference whose span holds the sheet refuses the op", async () => {
    const notes = sheetData(row(1, [["A1", "<f>SUM(Items:Notes!B2)</f><v>0</v>"]]));
    const r = await refusal(items({ notes }), [insertRows(2)], "three_d_reference");
    expect(r.formulas[0]).toContain("Notes!A1");
  });

  test("a formula the tokenizer cannot read on the sheet refuses the op", async () => {
    const more = [row(9, [["F9", "<f>SUM(B2:B4</f><v>0</v>"]])];
    const r = await refusal(items({ more }), [insertRows(2)], "formula_unparsed");
    expect(r.cells).toEqual(["Items!F9"]);
  });

  test("a rule formula the tokenizer cannot read on the sheet refuses the op, so its range never moves alone", async () => {
    const tail =
      '<conditionalFormatting sqref="D2:D6"><cfRule type="expression" priority="1" dxfId="0"><formula>SUM(D2:D4</formula></cfRule></conditionalFormatting>';
    const r = await refusal(items({ tail }), [insertRows(2)], "formula_unparsed");
    expect(r.cells).toEqual(["conditional format Items!D2:D6"]);
  });

  test("a table formula moves with the cells it reads, on another sheet and below its table", async () => {
    const other = await applied(items({ table: "Notes!$A$5*2" }), [
      insertRows(2, 1, { sheet: NOTES }),
    ]);
    const below = await applied(items({ table: "$F$20*2" }), [insertRows(10)]);
    expect([other, below].map((b) => b.model.sheets[0]?.tables[0]?.columns[3]?.calculated)).toEqual(
      ["Notes!$A$6*2", "$F$21*2"],
    );
  });

  test("a table formula that reads only its own row is no reason to refuse an op elsewhere", async () => {
    const b = await applied(items({ table: "T[[#This Row],[Qty]]*2" }), [
      insertRows(2, 1, { sheet: NOTES }),
    ]);
    expect(b.model.sheets[0]?.tables[0]?.columns[3]?.calculated).toBe("T[[#This Row],[Qty]]*2");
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
