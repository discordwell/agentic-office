import { describe, expect, test } from "vitest";
import { calcFlagEdit, rewriteCell } from "./index.ts";
import { book, row, sheetData } from "./fixtures/calc.fixture.ts";

describe("a cell's <v> and t rewritten in place", () => {
  test("a number drops t, text takes t=str, a boolean t=b, an error t=e, each <v> after <f>", () => {
    const cell = '<c r="B1" s="3" t="str"><f>A1&amp;"x"</f><v>old</v></c>';
    expect([
      rewriteCell(cell, { kind: "number", n: 7 }),
      rewriteCell(cell, { kind: "text", s: "a<b" }),
      rewriteCell(cell, { kind: "bool", b: true }),
      rewriteCell(cell, { kind: "error", e: "#N/A" }),
    ]).toEqual([
      '<c r="B1" s="3"><f>A1&amp;"x"</f><v>7</v></c>',
      '<c r="B1" s="3" t="str"><f>A1&amp;"x"</f><v>a&lt;b</v></c>',
      '<c r="B1" s="3" t="b"><f>A1&amp;"x"</f><v>1</v></c>',
      '<c r="B1" s="3" t="e"><f>A1&amp;"x"</f><v>#N/A</v></c>',
    ]);
  });

  test("a removed value leaves the formula and no t, and a member with nothing left closes itself", () => {
    expect([
      rewriteCell('<c r="B1" t="e"><f>1/0</f><v>#DIV/0!</v></c>', null),
      rewriteCell('<c r="C2" s="1" t="str"><v>x</v></c>', null),
    ]).toEqual(['<c r="B1"><f>1/0</f></c>', '<c r="C2" s="1"/>']);
  });

  test("a value goes after a self-closing <f/>, under the element's own prefix, with spaces kept", () => {
    expect([
      rewriteCell('<x:c r="B2"><x:f t="shared" si="0"/><x:v>4</x:v></x:c>', {
        kind: "number",
        n: 10,
      }),
      rewriteCell('<c r="B1"/>', { kind: "text", s: " a " }),
    ]).toEqual([
      '<x:c r="B2"><x:f t="shared" si="0"/><x:v>10</x:v></x:c>',
      '<c r="B1" t="str"><v xml:space="preserve"> a </v></c>',
    ]);
  });

  test("text XML cannot carry is written with Excel's escapes", () => {
    expect(rewriteCell('<c r="B1"><f>A1</f></c>', { kind: "text", s: "a\u0001_x0041_" })).toBe(
      '<c r="B1" t="str"><f>A1</f><v>a_x0001__x005F_x0041_</v></c>',
    );
  });
});

describe("fullCalcOnLoad on calcPr", () => {
  const flagged = (calcPr: string | undefined, on: boolean): string | null => {
    const b = book({
      sheets: [{ name: "S", body: sheetData(row(1, [["A1", "<v>1</v>"]])) }],
      ...(calcPr === undefined ? {} : { calcPr }),
    });
    const edit = calcFlagEdit(b.doc, on);
    if (edit === null) return null;
    const m = /<calcPr[^>]*\/>/u.exec("text" in edit ? edit.text : "");
    return m?.[0] ?? "no calcPr";
  };

  test("is added to a calcPr, removed from one, and a calcPr is written where the file had none", () => {
    expect([
      flagged('calcId="191029"', true),
      flagged('calcId="191029" fullCalcOnLoad="1"', false),
      flagged(undefined, true),
      flagged(undefined, false),
    ]).toEqual([
      '<calcPr calcId="191029" fullCalcOnLoad="1"/>',
      '<calcPr calcId="191029"/>',
      '<calcPr fullCalcOnLoad="1"/>',
      null,
    ]);
  });
});
