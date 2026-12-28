// Rule 6: a row added right after a region's last data row joins it, and every reference over exactly the region's
// data rows grows to take it. Items holds data rows 2 to 6 and a total row 7.
import { describe, expect, test } from "vitest";
import {
  applied,
  inputAt,
  insertRows,
  items,
  ITEMS,
  NOTES,
  partText,
  row,
  sheetData,
} from "./refs.fixture.ts";

const notesWith = (formula: string): string =>
  sheetData(row(1, [["A1", `<f>${formula}</f><v>0</v>`]]));

describe("rule 6: totals grow at a region's end", () => {
  test("1. the total over the data rows grows over the new row", async () => {
    const b = await applied(items(), [insertRows(7)]);
    expect(inputAt(b, ITEMS, "D8")).toBe("=SUM(D2:D7)");
  });

  test("2. a COUNTA outside the region over the same rows grows", async () => {
    const more = [row(11, [["H11", "<f>COUNTA(A2:A6)</f><v>5</v>"]])];
    const b = await applied(items({ more }), [insertRows(7)]);
    expect(inputAt(b, ITEMS, "H12")).toBe("=COUNTA(A2:A7)");
  });

  test("3. another sheet's SUMIF ranges over the data rows grow", async () => {
    const notes = notesWith('SUMIF(Items!A2:A6,"x3",Items!D2:D6)');
    const b = await applied(items({ notes }), [insertRows(7)]);
    expect(inputAt(b, NOTES, "A1")).toBe('=SUMIF(Items!A2:A7,"x3",Items!D2:D7)');
  });

  test("4. a conditional format over the data rows grows", async () => {
    const tail =
      '<conditionalFormatting sqref="D2:D6"><cfRule type="expression" priority="1" dxfId="0"><formula>D2&gt;100</formula></cfRule></conditionalFormatting>';
    const b = await applied(items({ tail }), [insertRows(7)]);
    expect(partText(b, ITEMS)).toContain('sqref="D2:D7"');
  });

  test.each([
    ["its own cells", "$D2&gt;100"],
    ["the row above", "$A2&lt;&gt;$A1"],
  ])("a conditional format that tests each row by %s does so still where a row goes in under the headings", async (_, formula) => {
    const tail = `<conditionalFormatting sqref="A2:D6"><cfRule type="expression" priority="1" dxfId="0"><formula>${formula}</formula></cfRule></conditionalFormatting>`;
    const b = await applied(items({ tail }), [insertRows(2)]);
    expect(partText(b, ITEMS)).toContain(`sqref="A2:D7"><cfRule type="expression" priority="1" dxfId="0"><formula>${formula}</formula>`);
  });

  test("a validation that holds each row against the next does so still where rows go in between the first two", async () => {
    const tail =
      '<dataValidations count="1"><dataValidation type="custom" sqref="B2:B6"><formula1>B2&lt;=B3</formula1></dataValidation></dataValidations>';
    const b = await applied(items({ tail }), [insertRows(3, 2)]);
    expect(partText(b, ITEMS)).toContain('sqref="B2:B8"><formula1>B2&lt;=B3</formula1>');
  });

  test("5. a validation range over the data rows grows", async () => {
    const tail =
      '<dataValidations count="1"><dataValidation type="whole" sqref="B2:B6"><formula1>0</formula1></dataValidation></dataValidations>';
    const b = await applied(items({ tail }), [insertRows(7)]);
    expect(b.model.sheets[0]?.validations[0]?.at[0]).toMatchObject({ top: 2, bottom: 7 });
  });

  test("6. a defined name over the data rows grows", async () => {
    const b = await applied(
      items({ names: '<definedName name="Totals">Items!$D$2:$D$6</definedName>' }),
      [insertRows(7)],
    );
    expect(b.model.names[0]?.formula).toBe("Items!$D$2:$D$7");
  });

  test("7. an absolute reference over the data rows grows as a relative one does", async () => {
    const more = [row(11, [["H11", "<f>MAX($C$2:$C$6)</f><v>60</v>"]])];
    const b = await applied(items({ more }), [insertRows(7)]);
    expect(inputAt(b, ITEMS, "H12")).toBe("=MAX($C$2:$C$7)");
  });

  test("8. a range over some of the data rows does not grow", async () => {
    const more = [row(11, [["H11", "<f>SUM(B3:B6)</f><v>0</v>"]])];
    const b = await applied(items({ more }), [insertRows(7)]);
    expect(inputAt(b, ITEMS, "H12")).toBe("=SUM(B3:B6)");
  });

  test("9. a range that ends above the last data row does not grow", async () => {
    const more = [row(11, [["H11", "<f>SUM(B2:B5)</f><v>0</v>"]])];
    const b = await applied(items({ more }), [insertRows(7)]);
    expect(inputAt(b, ITEMS, "H12")).toBe("=SUM(B2:B5)");
  });

  test("10. an insert after the total row joins nothing: the total keeps its rows", async () => {
    const b = await applied(items(), [insertRows(8)]);
    expect(inputAt(b, ITEMS, "D7")).toBe("=SUM(D2:D6)");
  });

  test("11. a region with no total row grows the references over its data rows", async () => {
    const notes = notesWith("SUM(Items!B2:B6)");
    const b = await applied(items({ total: false, notes }), [insertRows(7)]);
    expect(inputAt(b, NOTES, "A1")).toBe("=SUM(Items!B2:B7)");
  });

  test("12. arm wb-noclass follows Excel's rule: nothing grows and the new row takes no formula", async () => {
    const b = await applied(items(), [insertRows(7)], { classes: false });
    expect([inputAt(b, ITEMS, "D8"), inputAt(b, ITEMS, "D7")]).toEqual(["=SUM(D2:D6)", null]);
  });

  test("13. a low-confidence region grows nothing, and the receipt gives the call that widens each total", async () => {
    const b = await applied(items({ rows: 2 }), [insertRows(4)]);
    const note = b.outcome.notes.find((n) => n.note === "range_not_widened");
    expect([
      inputAt(b, ITEMS, "D5"),
      note === undefined ? null : JSON.stringify(note.call.input),
    ]).toEqual([
      "=SUM(D2:D3)",
      JSON.stringify({
        base: 1,
        sheet: "Items",
        cells: [{ at: "D5", expect: "=SUM(D2:D3)", value: "=SUM(D2:D4)" }],
      }),
    ]);
  });

  test("14. the new row fills its formula column from the group and takes the classes of the row above", async () => {
    const b = await applied(items(), [insertRows(7)]);
    const s = b.model.sheets[0];
    expect([inputAt(b, ITEMS, "D7"), s?.cells.get(7, 3)?.xf, s?.cells.get(7, 4)?.xf]).toEqual([
      "=B7*C7",
      1,
      1,
    ]);
  });

  test("15. three rows added after the data grow every total by three", async () => {
    const b = await applied(items(), [insertRows(7, 3)]);
    expect(inputAt(b, ITEMS, "D10")).toBe("=SUM(D2:D9)");
  });

  test("16. the receipt lists each range rule 6 widened", async () => {
    const tail =
      '<conditionalFormatting sqref="D2:D6"><cfRule type="expression" priority="1" dxfId="0"><formula>D2&gt;100</formula></cfRule></conditionalFormatting>';
    const b = await applied(items({ tail }), [insertRows(7)]);
    expect(b.outcome.structure[0]?.widened.map((w) => [w.at, w.to])).toEqual([
      ["Items!D8", "=SUM(D2:D7)"],
      ["Items!D2:D6", "D2:D7"],
    ]);
  });
});
