// A new result put into a cell as the file has it.
import { expect, test } from "vitest";
import type { CellValue } from "@agentic-office/contracts";
import { calcFlagEdit, rewriteCell } from "./index.ts";
import { row, sheet } from "./fixtures/calc.fixture.ts";

test("a cell keeps its look and its formula and takes the new result with its kind", () => {
  const given = '<c r="B1" s="3" t="str"><f>A1&amp;"x"</f><v>old</v></c>';
  const kinds: readonly [CellValue, string, string][] = [
    [{ kind: "number", n: 7 }, "", "7"], [{ kind: "text", s: "a<b" }, ' t="str"', "a&lt;b"], [{ kind: "bool", b: true }, ' t="b"', "1"], [{ kind: "error", e: "#N/A" }, ' t="e"', "#N/A"],
    [{ kind: "text", s: "a\u0001_x0041_" }, ' t="str"', "a_x0001__x005F_x0041_"],
  ];
  for (const [value, t, v] of kinds) expect(rewriteCell(given, value)).toBe(`<c r="B1" s="3"${t}><f>A1&amp;"x"</f><v>${v}</v></c>`);
  expect(rewriteCell('<c r="B1" t="e"><f>1/0</f><v>#DIV/0!</v></c>', null)).toBe('<c r="B1"><f>1/0</f></c>');
  expect(rewriteCell('<c r="C2" s="1" t="str"><v>x</v></c>', null)).toBe('<c r="C2" s="1"/>');
  expect(rewriteCell('<x:c r="B2"><x:f t="shared" si="0"/><x:v>4</x:v></x:c>', { kind: "number", n: 10 })).toBe('<x:c r="B2"><x:f t="shared" si="0"/><x:v>10</x:v></x:c>');
  expect(rewriteCell('<c r="B1"/>', { kind: "text", s: " a " })).toBe('<c r="B1" t="str"><v xml:space="preserve"> a </v></c>');
});

test("the mark that has Excel work a workbook out as it opens is set and taken off, whatever the file says of its sums", () => {
  const flagged = (calcPr: string | undefined, on: boolean): string | null => {
    const edit = calcFlagEdit(sheet([row(1, [["A1", "<v>1</v>"]])], calcPr === undefined ? {} : { calcPr }).doc, on);
    return edit === null ? null : (/<calcPr[^>]*\/>/u.exec("text" in edit ? edit.text : "")?.[0] ?? "none");
  };
  expect([flagged('calcId="191029"', true), flagged('calcId="191029" fullCalcOnLoad="1"', false), flagged(undefined, true), flagged(undefined, false)]).toEqual([
    '<calcPr calcId="191029" fullCalcOnLoad="1"/>', '<calcPr calcId="191029"/>', '<calcPr fullCalcOnLoad="1"/>', null,
  ]);
});
