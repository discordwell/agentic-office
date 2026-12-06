// expected_value_mismatch: the content now, the row's label, the column's header, and the cells of that region
// column that hold expect. With exactly one, the agent counted the wrong row, and the corrected call goes
// there.
import type { RefusalReason } from "@agentic-office/contracts";
import type { CellAt, Expect } from "@agentic-office/types";
import type { SheetModel } from "../sml/index.ts";
import { a1, addressAt, labelOf, shownAt, type Column, type PlanContext } from "./context.ts";
import { cellMatches, isEmpty, type Scalar } from "./expect.ts";

const HOLDERS = 10;

function holdersOf(
  ctx: PlanContext,
  sheet: SheetModel,
  at: CellAt,
  expect: Expect,
  col: Column,
): { at: string; label: string | null }[] {
  const r = col.region;
  if (r === undefined || Array.isArray(expect) || expect === null || expect === "") return [];
  const out: { at: string; label: string | null }[] = [];
  const view = { model: ctx.model, group: col.profile?.group ?? null };
  for (let row = r.data.first; row <= r.data.last && out.length < HOLDERS; row++) {
    if (row === at.row) continue;
    const here = { ...at, row };
    const c = sheet.cells.get(row, at.col);
    if (!isEmpty(c) && cellMatches(c, expect as Scalar, view))
      out.push({ at: a1(here), label: labelOf(ctx.model, sheet, here) });
  }
  return out;
}

export function mismatch(
  ctx: PlanContext,
  sheet: SheetModel,
  at: CellAt,
  expect: Expect,
  col: Column,
): RefusalReason {
  return {
    code: "expected_value_mismatch",
    at: addressAt(ctx.model, at),
    expect,
    now: shownAt(ctx.model, sheet, at),
    label: labelOf(ctx.model, sheet, at),
    header: col.profile?.header ?? null,
    holders: holdersOf(ctx, sheet, at, expect, col),
  };
}
