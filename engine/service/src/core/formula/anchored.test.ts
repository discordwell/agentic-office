import type { Area, SheetKey } from "@agentic-office/types";
import { describe, expect, it } from "vitest";
import { ORDER } from "./fixtures/sheets.ts";
import { anchorAfter, shiftAnchored, type CellPos, type LineChange } from "./index.ts";

const SHEET1 = 1 as SheetKey;
const DATA = 2 as SheetKey;
const site = { host: SHEET1, sheets: ORDER };
const rows = (at: number, delta: number, sheet: SheetKey = SHEET1): LineChange => ({
  sheet,
  axis: "row",
  at,
  delta,
});
const cols = (at: number, delta: number): LineChange => ({ sheet: SHEET1, axis: "col", at, delta });
const area = (top: number, left: number, bottom: number, right: number): Area => ({
  top,
  left,
  bottom,
  right,
});
const anchorOf = (r: Area): CellPos => ({ row: r.top, col: r.left });

describe("a rule's formula keeps its meaning when its anchor moves or is deleted", () => {
  it.for([
    ["F5>0.1", area(5, 6, 211, 6), rows(5, -1), "F5>0.1"],
    ["E8", area(8, 3, 9, 3), rows(8, -1), "E8"],
    ["F5>0.1", area(5, 6, 211, 6), rows(5, 1), "F6>0.1"],
    ["F5>0.1", area(5, 6, 211, 6), rows(100, -3), "F5>0.1"],
    ["$F$5>0.1", area(5, 6, 211, 6), rows(5, -1), "#REF!>0.1"],
    ["F4<F5", area(5, 6, 9, 6), rows(5, -1), "#REF!<F5"],
    ["F4<F5", area(5, 6, 9, 6), rows(4, -2), "#REF!<F4"],
    ["AND(B2>0,B2<$H$1)", area(2, 2, 40, 5), cols(2, -1), "AND(B2>0,B2<$G$1)"],
    ["AND(B2>0,B2<$H$1)", area(2, 2, 40, 5), cols(1, 1), "AND(C2>0,C2<$I$1)"],
    ["COUNTIF($A$2:$A$40,A2)>1", area(2, 1, 40, 1), rows(2, -1), "COUNTIF($A$2:$A$39,A2)>1"],
    ["Data!B5>F5", area(5, 6, 9, 6), rows(5, -1, DATA), "Data!#REF!>F5"],
    ["$A3<>$A2", area(2, 1, 9, 2), rows(3, 1), "$A3<>$A2"],
    ["$A2<>$A1", area(2, 1, 9, 2), rows(5, 2), "$A2<>$A1"],
    ["$A2<>$A1", area(2, 1, 9, 2), rows(2, 1), "$A3<>$A2"],
    ["$B2>300", area(12, 1, 14, 2), rows(5, 1), "$B2>300"],
    ["B$2<>A$2", area(3, 2, 9, 12), cols(2, 1), "C$2<>B$2"],
  ] as const)("%s on %o after %o is %s", ([formula, range, change, expected]) => {
    const out = shiftAnchored(formula, anchorOf(range), [range], site, change);
    expect(out.ok ? out.text : out.why).toBe(expected);
  });
  it.for([
    ["$B2>300", "$B2>300"],
    ["$A2<>$A1", "$A2<>$A1"],
    ["$B2>$H$1", "$B2>$H$1"],
    ["$B2>$H$9", "$B2>$H$10"],
  ] as const)("%s on rows that grew to take a new first one in is %s", ([formula, expected]) => {
    const out = shiftAnchored(formula, { row: 2, col: 1 }, [area(2, 1, 9, 2)], site, rows(2, 1), { row: 2, col: 1 });
    expect(out.ok ? out.text : out.why).toBe(expected);
  });
  it("a rule whose every cell is deleted is gone", () => {
    expect(
      shiftAnchored("F5>0.1", { row: 5, col: 6 }, [area(5, 6, 6, 6)], site, rows(5, -2)),
    ).toEqual({ ok: false, why: "gone" });
  });
  it("a reference that, read from the new anchor, names a deleted cell is broken", () => {
    const out = shiftAnchored("E7", { row: 8, col: 3 }, [area(8, 3, 9, 3)], site, rows(7, -2));
    expect(out.ok && { text: out.text, broken: out.broken.length }).toEqual({
      text: "#REF!",
      broken: 1,
    });
  });
});

describe("the anchor after an op is the old anchor, else the first cell the op keeps", () => {
  it.for([
    [[area(5, 6, 211, 6)], rows(5, -1), { row: 6, col: 6 }],
    [[area(5, 6, 211, 6)], rows(5, 2), { row: 5, col: 6 }],
    [[area(5, 2, 9, 4)], cols(2, -2), { row: 5, col: 4 }],
    [[area(5, 6, 6, 6), area(20, 6, 30, 6)], rows(5, -2), { row: 20, col: 6 }],
    [[area(5, 6, 6, 6)], rows(5, -2), null],
  ] as const)("%o after %o is %o", ([ranges, change, expected]) => {
    expect(anchorAfter(anchorOf(ranges[0]), ranges, change)).toEqual(expected);
  });
});
