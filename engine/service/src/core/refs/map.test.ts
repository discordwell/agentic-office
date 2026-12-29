import { describe, expect, test } from "vitest";
import type { DraftCoordinates, LineShift, SheetRemovedShift } from "@agentic-office/contracts";
import type { DraftRev, OpId, SheetKey } from "@agentic-office/types";
import { mapForward, mapRangeForward } from "./index.ts";

const S = 1 as SheetKey;
const rev = (n: number): DraftRev => n as DraftRev;
const shift = (axis: "row" | "col", at: number, delta: number, op = 1, sheet = S): LineShift => ({
  sheet,
  axis,
  at,
  delta,
  op: op as OpId,
});
const draft = (
  n: number,
  shifts: LineShift[],
  removed: SheetRemovedShift[] = [],
): DraftCoordinates => ({
  draft: rev(n),
  shifts,
  renames: [],
  added: [],
  removed,
  by: { principal: "user:test", kind: "agent", author: "Test" },
});
const cell = (row: number, col: number, sheet = S) => ({ sheet, row, col });

describe("mapForward", () => {
  test("a cell on a deleted line is gone, with the op and the draft that took it", () => {
    const h = [draft(1, [shift("row", 3, 1)]), draft(2, [shift("row", 5, -2, 7)])];
    expect(mapForward(cell(4, 1), rev(0), rev(2), h)).toEqual({
      ok: false,
      why: "line_deleted",
      op: 7,
      draft: 2,
    });
  });

});

describe("mapRangeForward", () => {
  const range = (top: number, bottom: number) => ({ sheet: S, top, left: 4, bottom, right: 4 });

  test("a range that loses every line is line_deleted", () => {
    const h = [draft(1, [shift("row", 5, -5, 4)])];
    expect(mapRangeForward(range(6, 8), rev(0), rev(1), h)).toEqual({
      ok: false,
      why: "line_deleted",
      op: 4,
      draft: 1,
    });
  });
});
