// A colour rule's formula is written for the first of its cells. A row put in right under the headings once left it one row off, so that
// another line of the list was coloured.
import type { Area, SheetKey } from "@agentic-office/types";
import { expect, test } from "vitest";
import { ORDER } from "./fixtures/sheets.ts";
import { anchorAfter, shiftAnchored, type CellPos, type LineChange } from "./index.ts";

const site = { host: 1 as SheetKey, sheets: ORDER };
const rows = (at: number, delta: number, sheet = 1): LineChange => ({ sheet: sheet as SheetKey, axis: "row", at, delta });
const cols = (at: number, delta: number): LineChange => ({ ...rows(at, delta), axis: "col" });
const area = (top: number, left: number, bottom: number, right: number): Area => ({ top, left, bottom, right });
const first = (r: Area): CellPos => ({ row: r.top, col: r.left });

test("a rule's formula reads the same cells for each cell of the rule, wherever lines go in or out", () => {
  const cases = [
    ["F5>0.1", area(5, 6, 211, 6), rows(5, -1), "F5>0.1"],
    ["F5>0.1", area(5, 6, 211, 6), rows(5, 1), "F6>0.1"],
    ["$F$5>0.1", area(5, 6, 211, 6), rows(5, -1), "#REF!>0.1"],
    ["F4<F5", area(5, 6, 9, 6), rows(4, -2), "#REF!<F4"],
    ["AND(B2>0,B2<$H$1)", area(2, 2, 40, 5), cols(2, -1), "AND(B2>0,B2<$G$1)"],
    ["COUNTIF($A$2:$A$40,A2)>1", area(2, 1, 40, 1), rows(2, -1), "COUNTIF($A$2:$A$39,A2)>1"],
    ["Data!B5>F5", area(5, 6, 9, 6), rows(5, -1, 2), "Data!#REF!>F5"],
    ["$A2<>$A1", area(2, 1, 9, 2), rows(2, 1), "$A3<>$A2"],
    ["$B2>300", area(12, 1, 14, 2), rows(5, 1), "$B2>300"],
  ] as const;
  const now = cases.map(([formula, range, change]) => shiftAnchored(formula, first(range), [range], site, change));
  expect(now.map((r) => (r.ok ? r.text : r.why))).toEqual(cases.map(([, , , text]) => text));
  expect(shiftAnchored("F5>0.1", { row: 5, col: 6 }, [area(5, 6, 6, 6)], site, rows(5, -2))).toEqual({ ok: false, why: "gone" });
});

test("a rule that takes a new first row in under its headings holds each row against its own cells", () => {
  const grown = ["$B2>300", "$A2<>$A1", "$B2>$H$1", "$B2>$H$9"].map((f) => shiftAnchored(f, { row: 2, col: 1 }, [area(2, 1, 9, 2)], site, rows(2, 1), { row: 2, col: 1 }));
  expect(grown.map((r) => r.ok && r.text)).toEqual(["$B2>300", "$A2<>$A1", "$B2>$H$1", "$B2>$H$10"]);
});

test("the cell a rule is written for is the first one that is left of it", () => {
  const long = [area(5, 6, 211, 6)], two = [area(5, 6, 6, 6), area(20, 6, 30, 6)];
  const after = [anchorAfter(first(long[0]!), long, rows(5, -1)), anchorAfter(first(long[0]!), long, rows(5, 2)), anchorAfter(first(two[0]!), two, rows(5, -2)), anchorAfter(first(two[0]!), two.slice(0, 1), rows(5, -2))];
  expect(after).toEqual([{ row: 6, col: 6 }, { row: 5, col: 6 }, { row: 20, col: 6 }, null]);
});
