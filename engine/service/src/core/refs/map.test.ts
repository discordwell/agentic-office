import { describe, expect, test } from "vitest";
import type { DraftCoordinates, LineShift, SheetRemovedShift } from "@agentic-office/contracts";
import type { DraftRev, OpId, SheetKey } from "@agentic-office/types";
import { mapForward, mapRangeForward } from "./index.ts";

const S = 1 as SheetKey;
const T = 2 as SheetKey;
const rev = (n: number): DraftRev => n as DraftRev;
const shift = (axis: "row" | "col", at: number, delta: number, op = 1, sheet = S): LineShift => ({
  sheet,
  axis,
  at,
  delta,
  op: op as OpId,
});
const gone = (sheet: SheetKey, op: number): SheetRemovedShift => ({ sheet, op: op as OpId });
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
  test("a cell below an insert moves down by the lines inserted, and says it moved", () => {
    const h = [draft(1, [shift("row", 120, 1)])];
    expect(mapForward(cell(150, 4), rev(0), rev(1), h)).toEqual({
      ok: true,
      at: cell(151, 4),
      moved: true,
    });
  });

  test("a cell above the insert, on another sheet, or past the drafts asked for stays where it was", () => {
    const h = [draft(1, [shift("row", 120, 1)]), draft(2, [shift("row", 1, 5)])];
    expect(mapForward(cell(119, 4), rev(0), rev(1), h)).toEqual({
      ok: true,
      at: cell(119, 4),
      moved: false,
    });
    expect(mapForward(cell(150, 4, T), rev(0), rev(2), h)).toEqual({
      ok: true,
      at: cell(150, 4, T),
      moved: false,
    });
    expect(mapForward(cell(150, 4), rev(1), rev(1), h)).toEqual({
      ok: true,
      at: cell(150, 4),
      moved: false,
    });
  });

  test("the drafts apply in order, each shift after the one before it", () => {
    const h = [
      draft(2, [shift("col", 2, -1, 3)]),
      draft(1, [shift("row", 10, 2), shift("col", 1, 1, 2)]),
    ];
    expect(mapForward(cell(10, 3), rev(0), rev(2), h)).toEqual({
      ok: true,
      at: cell(12, 3),
      moved: true,
    });
  });

  test("a cell on a deleted line is gone, with the op and the draft that took it", () => {
    const h = [draft(1, [shift("row", 3, 1)]), draft(2, [shift("row", 5, -2, 7)])];
    expect(mapForward(cell(4, 1), rev(0), rev(2), h)).toEqual({
      ok: false,
      why: "line_deleted",
      op: 7,
      draft: 2,
    });
  });

  test("a cell on a deleted sheet is gone", () => {
    const h = [draft(1, [], [gone(S, 1)])];
    expect(mapForward(cell(1, 1), rev(0), rev(1), h)).toMatchObject({
      ok: false,
      why: "sheet_deleted",
      draft: 1,
    });
  });

  test("a deleted sheet's cell names the op that deleted that sheet, not another op of its draft", () => {
    const h = [draft(3, [shift("row", 2, 1, 4, T)], [gone(S, 6), gone(T, 5)])];
    const range = { sheet: S, top: 1, left: 1, bottom: 2, right: 2 };
    expect([
      mapForward(cell(1, 1), rev(0), rev(3), h),
      mapForward(cell(9, 9, T), rev(0), rev(3), h),
      mapRangeForward(range, rev(0), rev(3), h),
    ]).toEqual([
      { ok: false, why: "sheet_deleted", op: 6, draft: 3 },
      { ok: false, why: "sheet_deleted", op: 5, draft: 3 },
      { ok: false, why: "sheet_deleted", op: 6, draft: 3 },
    ]);
  });
});

describe("mapRangeForward", () => {
  const range = (top: number, bottom: number) => ({ sheet: S, top, left: 4, bottom, right: 4 });

  test("a range grows over an insert inside it and shrinks with a delete of some of its lines", () => {
    const h = [draft(1, [shift("row", 6, 2)]), draft(2, [shift("row", 8, -3)])];
    expect(mapRangeForward(range(5, 9), rev(0), rev(2), h)).toEqual({
      ok: true,
      range: range(5, 8),
    });
  });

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
