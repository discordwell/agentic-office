// The graph made of the forms of a workbook's formulas says the same readers of every cell, in the same order, as the
// one made formula by formula.
import { expect, test } from "vitest";
import type { CellAt, SheetKey } from "@agentic-office/types";
import { dependencyGraph, readFormula } from "../formula/index.ts";
import { formulaCells } from "./cells.ts";
import { book, row, sheetData, type Book } from "./fixtures/calc.fixture.ts";
import { modelGraph } from "./model-graph.ts";
import { sheetNamesOf, tableCells } from "./ref-cells.ts";

const ROWS = 12;
/** A column of one formula each, written for every row of a list. */
const FORMS: readonly ((r: number) => string)[] = [
  (r) => `A${r}*2`,
  (r) => `SUM($A$2:A${r})`,
  (r) => `SUM(A${r}:$A$${ROWS + 1})`,
  (r) => `IF(B${r}=B${r - 1},C${r - 1}+1,1)`,
  () => "SUM($A:$A)",
  (r) => `SUM($${r}:$${r})-Rate`,
  (r) => `Other!A${r}+SUM(S:Other!A${r})`,
  (r) => (r === 5 ? "INDIRECT(\"A\"&amp;2)" : `MAX(B${r}:AK${r + 1})`),
  (r) => `A${r}+)`,
  () => "Beside*2+Further",
  (r) => `SUMIF($A$2:$A$9,A${r},B$2)`,
];

function given(): Book {
  const letter = (k: number): string => String.fromCharCode(66 + k);
  const rows = Array.from({ length: ROWS }, (_, k) => k + 2).map((r) => row(r, [[`A${r}`, `<v>${r}</v>`], ...FORMS.map((f, k) => [`${letter(k)}${r}`, `<f>${f(r)}</f><v>1</v>`] as const)]));
  const total = row(ROWS + 2, [[`A${ROWS + 2}`, `<f>SUBTOTAL(9,A2:A${ROWS + 1})</f><v>66</v>`]]);
  return book({ sheets: [{ name: "S", body: sheetData(...rows, total) }, { name: "Other", body: sheetData(...rows) }], names: '<definedName name="Beside">S!$A2</definedName><definedName name="Further">Beside+Rate</definedName><definedName name="Rate">S!$A$3:$A$4</definedName>' });
}

test("every cell has the readers, and is followed by the cells, that the formulas read one by one give it", () => {
  const { model } = given();
  const names = sheetNamesOf(model);
  const alone = dependencyGraph({
    sheets: model.sheets.map((s) => s.key),
    formulas: formulaCells(model).flatMap((c) => (c.formula === null ? [] : [{ at: c.at, reading: c.formula }])),
    names: model.names.map((n) => ({ name: n.name, scope: n.scope, reading: readFormula(n.formula, names) })),
    table: (ref, at) => tableCells(model, ref, at),
  });
  const forms = modelGraph(model);
  expect(forms.opaque).toEqual(alone.opaque);
  for (const sheet of [1, 2] as SheetKey[])
    for (let r = 1; r <= ROWS + 3; r++)
      for (let col = 1; col <= 13; col++) {
        const at: CellAt = { sheet, row: r, col };
        const cell = { sheet, top: r, left: col, bottom: r, right: col };
        expect(forms.precedents(at)).toEqual(alone.precedents(at));
        expect(forms.dependents(cell)).toEqual(alone.dependents(cell));
        expect(forms.dependents({ ...cell, bottom: r + 3, right: col + 2 })).toEqual(alone.dependents({ ...cell, bottom: r + 3, right: col + 2 }));
        expect(forms.closure([at])).toEqual(alone.closure([at]));
      }
});
