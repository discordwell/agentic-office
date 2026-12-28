// The last word on a sheet's edits: a formula is written only where somebody wrote a line that asks for it.
import { expect, test } from "vitest";
import type { Problem, SheetEdit } from "./edits.ts";
import { nobodyWrote } from "./nobody-wrote.ts";
import { parseSheet } from "./parse.ts";
import { emptyLayout } from "./sheet.ts";

test("a formula that only a line as laid out asks for is refused, and one of a line written again is not", () => {
  const share = { top: 2, left: 3, bottom: 6, right: 3 };
  const base = {
    ...emptyLayout("Fees"),
    text: "C2:C6: =B2/$B$5",
    entries: new Map([["C2:C6", { kind: "range", area: share, formula: "=B2/$B$5", column: false, key: "C2:C6", line: 1 } as const]]),
  };
  const fill = (formula: string, line: number): SheetEdit => ({
    kind: "fill", sheet: "Fees", range: "C2:C5", formula, expect: null,
    from: { file: "sheets/Fees.md", lines: [line], before: "", after: formula },
  });
  const over = (text: string, readAs = text): { edits: SheetEdit[]; problems: Problem[] } => {
    const c = { path: "sheets/Fees.md", base, edits: [fill("=B2/$B$4", 2)], problems: [] as Problem[] };
    nobodyWrote(c, parseSheet(text), parseSheet(readAs));
    return c;
  };
  const laid = over("insert 1 row before 4\nC2:C6: =B2/$B$5\n");
  expect(laid.edits).toEqual([]);
  expect(laid.problems).toMatchObject([{ file: "sheets/Fees.md", text: "C2:C6: =B2/$B$5", fault: true }]);
  const written = over("insert 1 row before 4\nC2:C6: =B2/$B$4\n");
  expect(written.edits).toHaveLength(1);
  expect(written.problems).toEqual([]);
  // One in the numbers after the insert, which the save reads back into those of the layout.
  expect(over("insert 1 row before 4\nC2:C6: =B2/$B$6\n", "insert 1 row before 4\nC2:C6: =B2/$B$5\n").problems).toEqual([]);
});
