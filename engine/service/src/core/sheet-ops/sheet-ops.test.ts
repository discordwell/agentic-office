import { describe, expect, test } from "vitest";
import type { SheetKey } from "@agentic-office/types";
import { applySheetOps, type SheetCellOp, type SheetOpsOutcome } from "./index.ts";
import { context, priced, range, reopen, row, type Book } from "./ops.fixture.ts";

type Applied = Extract<SheetOpsOutcome, { ok: true }>;

async function apply(b: Book, ops: SheetCellOp[], ctx = context()): Promise<SheetOpsOutcome> {
  return applySheetOps(b, ops, ctx);
}

function applied(o: SheetOpsOutcome): Applied {
  if (!o.ok) throw new Error(`refused: ${JSON.stringify(o.reason)}`);
  return o;
}

const code = (o: SheetOpsOutcome): string | null => (o.ok ? null : o.reason.code);

const set = (r: number, c: number, value: unknown, extra: object = {}): SheetCellOp =>
  ({ op: "set_cells", items: [{ at: range(r, c), value, ...extra }] }) as SheetCellOp;

describe("set_cells", () => {
  test("a write into one inner cell of a merge goes to its top-left; a range across part of it is refused", async () => {
    const b = priced(
      {},
      [row(9, [["A9", "<v>1</v>"]])],
      '<mergeCells count="1"><mergeCell ref="A9:C9"/></mergeCells>',
    );
    const o = applied(await apply(b, [set(9, 2, 5, { expect: 1 })]));
    expect(o.notes).toContainEqual({
      note: "merged_anchor",
      from: "Items!B9",
      to: "Items!A9",
      merge: "Items!A9:C9",
    });
    const r = await apply(b, [{ op: "set_cells", items: [{ at: range(9, 2, 9, 4), value: 1 }] }]);
    expect(code(r)).toBe("in_merged_cell");
  });

  test("formulas are checked: an unknown function, an unknown name, a new spill, a range where one value goes, a cycle", async () => {
    const codes = await Promise.all(
      ["=SUMM(B2:B6)", "=Rate*2", "=SORT(B2:B6)", "=B2:B6*2", "=H9+1"].map(async (f, i) =>
        code(await apply(priced(), [set(9, 8, i === 4 ? "=H9+1" : f)])),
      ),
    );
    expect(codes).toEqual([
      "function_unknown",
      "name_unknown",
      "unsupported_in_v1",
      "formula_invalid",
      "circular_reference",
    ]);
  });

});

describe("sheets", () => {
  test("a sheet name is checked, and the last visible sheet stays visible", async () => {
    const names = await Promise.all(
      ["Items", "a:b", "History", "x".repeat(32)].map(async (name) => {
        const r = await apply(priced(), [{ op: "add_sheet", name, after: null }]);
        return r.ok || r.reason.code !== "sheet_name_invalid" ? null : r.reason.why;
      }),
    );
    expect(names).toEqual(["taken", "bad_character", "reserved", "too_long"]);
    const hidden = applied(await apply(priced(), [{ op: "hide_sheet", sheet: 2 as SheetKey }]));
    expect(code(await apply(hidden.next, [{ op: "hide_sheet", sheet: 1 as SheetKey }]))).toBe(
      "last_visible_sheet",
    );
    const back = applied(await apply(hidden.next, [{ op: "unhide_sheet", sheet: 2 as SheetKey }]));
    expect(reopen(back.next.doc).model.sheets.map((s) => s.state)).toEqual(["visible", "visible"]);
  });

});

