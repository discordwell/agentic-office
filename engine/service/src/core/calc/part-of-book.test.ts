import { expect, test } from "vitest";
import type { CellAt, SheetKey } from "@agentic-office/types";
import { partOfBook } from "./index.ts";
import { row, sheet } from "./fixtures/calc.fixture.ts";

test("a formula is worked out from every cell it reads, in whatever order the file has its rows", () => {
  const cells = [1, 2, 3].map((r) => row(r, [[`A${r}`, `<v>${r}</v>`]]));
  const { model } = sheet([row(9, [["C9", "<f>SUM(A1:A3)</f><v>6</v>"]]), ...cells]);
  const at: CellAt = { sheet: 1 as SheetKey, row: 9, col: 3 };
  const [part] = partOfBook(model, [at]).model.sheets;
  expect([1, 2, 3].map((r) => part?.cells.get(r, 1)?.cached)).toEqual([1, 2, 3].map((n) => ({ kind: "number", n })));
});
