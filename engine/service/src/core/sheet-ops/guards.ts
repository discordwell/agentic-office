// The guards every value write meets: a cell that belongs to a spill, a legacy array over more than one cell, a data
// table, a pivot, a table's header row or a rich value is read-only; rich text is not edited inside; and a write
// meets a merged range whole or not at all, an inner cell going to its top-left, but for one that undoes the merges it
// meets (merges.ts). So is a cell of a table's totals row whose column names no total, for a figure typed there: Excel
// would not open the file without a repair prompt.
import type { RefusalReason } from "@agentic-office/contracts";
import { formatA1, type CellAt, type RangeAt } from "@agentic-office/types";
import { partXml } from "../opc/index.ts";
import { elementOf, type CellModel, type SheetModel, type TableModel } from "../sml/index.ts";
import { childElements, localName, tagName } from "../xml/index.ts";
import { addressAt, rangeText, type PlanContext } from "./context.ts";

const inside = (
  r: RangeAt | { top: number; left: number; bottom: number; right: number },
  row: number,
  col: number,
): boolean => row >= r.top && row <= r.bottom && col >= r.left && col <= r.right;

/** The formula cell whose spill or array ref covers a member, for the refusal's owner. */
function ownerOf(sheet: SheetModel, at: CellAt): CellModel | undefined {
  for (const r of sheet.cells.rowNumbers()) {
    if (r > at.row) break;
    for (const c of sheet.cells.row(r)) {
      const spill = c.formula?.spill ?? c.formula?.dataTable?.ref ?? null;
      if (spill !== null && inside(spill, at.row, at.col)) return c;
    }
  }
  return undefined;
}

type ReadOnlyWhy = Extract<RefusalReason, { code: "read_only_cell" }>["why"];

export function readOnlyWhy(c: CellModel): ReadOnlyWhy | null {
  switch (c.role) {
    case "spill_anchor":
    case "spill_member":
      return "spill";
    case "array_master":
    case "array_member":
      return "array";
    case "data_table_member":
      return "data_table";
    case "pivot_cell":
      return "pivot";
    case "own":
      return c.formula?.storage === "data_table"
        ? "data_table"
        : c.vm !== null
          ? "rich_value"
          : null;
  }
}

/** The number of runs of a rich-text cell's string, shared or inline. */
function runsOf(ctx: PlanContext, sheet: SheetModel, c: CellModel): number {
  const element = elementOf(ctx.doc, sheet, c.at) ?? "";
  const count = (xml: string): number => (xml.match(/<(?:[\w.-]+:)?r>/gu) ?? []).length;
  if (!/\st\s*=\s*["']s["']/u.test(element)) return count(element);
  const index = Number(/<(?:[\w.-]+:)?v>\s*(\d+)\s*</u.exec(element)?.[1] ?? Number.NaN);
  const sst =
    ctx.model.strings.part === null ? undefined : partXml(ctx.doc, ctx.model.strings.part);
  if (sst?.ok !== true || !Number.isInteger(index)) return 0;
  const t = sst.xml.tokens;
  const si = childElements(t, t.root).filter((k) => localName(tagName(t, k)) === "si")[index];
  return si === undefined
    ? 0
    : childElements(t, si).filter((k) => localName(tagName(t, k)) === "r").length;
}

/** The table whose column the cell heads. */
export const headedBy = (sheet: SheetModel, at: CellAt): TableModel | undefined =>
  sheet.tables.find((t) => t.header && t.range.top === at.row && inside(t.range, at.row, at.col));

/**
 * read_only_cell or rich_text_cell for a value written at `at`, or null. A table's heading is read-only to a fill; a set
 * asks with `heading`, as it renames the column (headings.ts).
 */
export function readOnlyCell(
  ctx: PlanContext,
  sheet: SheetModel,
  at: CellAt,
  heading = false,
): RefusalReason | null {
  const address = addressAt(ctx.model, at);
  const header = heading ? undefined : headedBy(sheet, at);
  if (header !== undefined)
    return { code: "read_only_cell", at: address, why: "table_header", owner: header.name };
  // What a pivot table draws is its own, a cell that it leaves empty too.
  const pivot = ctx.model.kept.find((k) => k.kind === "pivot_table" && k.occupies.some((o) => o.sheet === sheet.key && inside(o.range, at.row, at.col)));
  if (pivot !== undefined) {
    const [counts] = pivot.reads;
    return { code: "read_only_cell", at: address, why: "pivot", owner: counts === undefined ? address : rangeText(ctx.model, { sheet: counts.sheet, ...counts.range }) };
  }
  const c = sheet.cells.get(at.row, at.col);
  if (c === undefined) return null;
  const why = readOnlyWhy(c);
  if (why !== null) {
    const anchor =
      c.formula?.spill != null || c.formula?.dataTable != null ? c : ownerOf(sheet, at);
    const ref = anchor?.formula?.spill ?? anchor?.formula?.dataTable?.ref ?? null;
    const owner = ref === null ? address : rangeText(ctx.model, ref);
    return { code: "read_only_cell", at: address, why, owner };
  }
  // Who need not say what a cell holds writes over it whole, words of several looks too.
  if (c.rich && !ctx.expectOptional) return { code: "rich_text_cell", at: address, runs: runsOf(ctx, sheet, c) };
  return null;
}

/**
 * read_only_cell for a figure typed in a table's totals row where its column names no total: the table's part has a form
 * for a label and for a formula there (totals-row.ts), and for no other value.
 */
export function figureInTotals(ctx: PlanContext, sheet: SheetModel, at: CellAt): RefusalReason | null {
  const t = sheet.tables.find((x) => x.totals && x.range.bottom === at.row && inside(x.range, at.row, at.col));
  if (t === undefined || t.namesTotal[at.col - t.range.left] !== false) return null;
  return { code: "read_only_cell", at: addressAt(ctx.model, at), why: "table_totals", owner: t.name };
}

/** Whether the range, which meets the merge, holds a cell of it besides its first. */
const pastFirst = (m: RangeAt, r: RangeAt): boolean =>
  Math.min(m.bottom, r.bottom) > m.top || Math.min(m.right, r.right) > m.left;

export type Merged =
  | {
      readonly ok: true;
      readonly range: RangeAt;
      readonly skip: (at: CellAt) => boolean;
      /** The merges the write undoes. */
      readonly undone: readonly RangeAt[];
    }
  | { readonly ok: false; readonly reason: RefusalReason };

/**
 * A write's range against the sheet's merges. One inner cell of a merge goes to its top-left (merged_anchor); a
 * range that covers part of a merge is refused; inner cells of a merge the range covers whole are skipped. With `split`
 * every cell is written where it is, and a merge that holds one past its first cell is undone.
 */
export function againstMerges(
  ctx: PlanContext,
  sheet: SheetModel,
  range: RangeAt,
  split = false,
): Merged {
  const single = range.top === range.bottom && range.left === range.right;
  const hit = sheet.merges.filter(
    (m) =>
      m.top <= range.bottom &&
      range.top <= m.bottom &&
      m.left <= range.right &&
      range.left <= m.right,
  );
  if (split)
    return { ok: true, range, skip: () => false, undone: hit.filter((m) => pastFirst(m, range)) };
  if (single) {
    const m = hit[0];
    if (m === undefined || (m.top === range.top && m.left === range.left))
      return { ok: true, range, skip: () => false, undone: [] };
    const to = { ...range, bottom: m.top, top: m.top, left: m.left, right: m.left };
    ctx.notes.push({
      note: "merged_anchor",
      from: addressAt(ctx.model, { sheet: range.sheet, row: range.top, col: range.left }),
      to: addressAt(ctx.model, { sheet: range.sheet, row: m.top, col: m.left }),
      merge: rangeText(ctx.model, m),
    });
    return { ok: true, range: to, skip: () => false, undone: [] };
  }
  const partial = hit.find(
    (m) =>
      m.top < range.top || m.bottom > range.bottom || m.left < range.left || m.right > range.right,
  );
  if (partial !== undefined)
    return {
      ok: false,
      reason: {
        code: "in_merged_cell",
        range: rangeText(ctx.model, range),
        merge: rangeText(ctx.model, partial),
        topLeft: formatA1(
          { top: partial.top, left: partial.left, bottom: partial.top, right: partial.left },
          null,
        ),
      },
    };
  return {
    ok: true,
    range,
    skip: (at) =>
      hit.some((m) => inside(m, at.row, at.col) && !(m.top === at.row && m.left === at.col)),
    undone: [],
  };
}

/** What an inner cell of a merge may be sent, since it is not written: nothing. */
export const blank = (v: unknown): boolean => v === null || v === "" || v === undefined;
