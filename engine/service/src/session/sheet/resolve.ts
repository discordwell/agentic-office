// The older-base rule for one target: a range named in draft `base`, mapped forward through the coordinate history
// and decided in order: gone (target_deleted); changed since base by an op or a person (stale_cell); moved and
// unchanged (applied at the new address, noted); unless `expect` matches the cell at the literal address and not the
// mapped one, which the caller turns into address_shifted. A formula in `expect` names base cells too, so both cells
// are read against it moved to the current draft. A sheet this proposal added has no earlier history, so its
// addresses are taken as they are under any base.
import type {
  DraftCoordinates,
  RefusalReason,
  SheetReceiptNote,
} from "@agentic-office/contracts";
import {
  formatA1,
  quoteSheet,
  type CellAt,
  type DraftRev,
  type Expect,
  type OpId,
  type RangeAt,
  type SheetKey,
} from "@agentic-office/types";
import { keyOf } from "../../core/calc/index.ts";
import { mapForward, mapRangeForward } from "../../core/refs/map.ts";
import { shownAt } from "../../core/sheet-ops/context.ts";
import { cellMatches, expectAt } from "../../core/sheet-ops/expect.ts";
import { forwardExpect } from "./forward.ts";
import { a1, addedSince, coordinatesOf, namesAt } from "./names.ts";
import type { SheetView } from "./types.ts";

export interface Mapping {
  readonly view: SheetView;
  readonly base: DraftRev;
  readonly history: readonly DraftCoordinates[];
  readonly added: ReadonlySet<SheetKey>;
  readonly notes: SheetReceiptNote[];
}

export function mappingOf(view: SheetView, base: DraftRev): Mapping {
  return { view, base, history: coordinatesOf(view), added: addedSince(view, base), notes: [] };
}

type Area = Omit<RangeAt, "sheet">;
const areaOf = (r: RangeAt): Area => ({
  top: r.top,
  left: r.left,
  bottom: r.bottom,
  right: r.right,
});
const cellArea = (c: CellAt): Area => ({ top: c.row, left: c.col, bottom: c.row, right: c.col });
const same = (a: RangeAt, b: RangeAt): boolean =>
  a.top === b.top && a.left === b.left && a.bottom === b.bottom && a.right === b.right;

/** "Lines!D150" with the name the sheet had in draft base. */
export function sentText(m: Mapping, sheet: SheetKey, area: Area): string {
  return `${quoteSheet(namesAt(m.view, m.base).get(sheet) ?? String(sheet))}!${formatA1(area, null)}`;
}

const deleted = (at: string, op: OpId, draft: DraftRev): RefusalReason => ({
  code: "target_deleted",
  at,
  byOp: op,
  inDraft: draft,
});

/** The first change after base to a cell of the range, at most a window of it. */
function changedSince(m: Mapping, r: RangeAt) {
  for (const h of m.view.history) {
    if (h.draft <= m.base || h.changed.length === 0) continue;
    const byKey = new Map(h.changed.map((c) => [c.target, c.by]));
    for (let row = r.top; row <= Math.min(r.bottom, r.top + 999); row++)
      for (let col = r.left; col <= Math.min(r.right, r.left + 99); col++) {
        const at = mapForward({ sheet: r.sheet, row, col }, m.base, h.draft, m.history);
        const by = at.ok ? byKey.get(keyOf(at.at)) : undefined;
        if (by !== undefined) return { at: { sheet: r.sheet, row, col }, by };
      }
  }
  return null;
}

/** Whether every cell of `r` in the current draft answers `e`, read as written for `from`. */
export function matchesAt(m: Mapping, r: RangeAt, e: Expect | undefined, from: RangeAt): boolean {
  if (e === undefined) return false;
  const model = m.view.state.model;
  const sheet = model.sheets.find((s) => s.key === r.sheet);
  if (sheet === undefined) return false;
  for (let row = r.top; row <= r.bottom; row++)
    for (let col = r.left; col <= r.right; col++) {
      const at = { sheet: r.sheet, row: from.top + row - r.top, col: from.left + col - r.left };
      const want = expectAt(e, from, at);
      if (
        want === undefined ||
        !cellMatches(sheet.cells.get(row, col), want, { model, group: null })
      )
        return false;
    }
  return true;
}

export type RangeResolved =
  | { readonly ok: true; readonly range: RangeAt }
  | { readonly ok: false; readonly reason: RefusalReason }
  /** address_shifted: expect holds at the literal address and not at the mapped one. */
  | { readonly ok: false; readonly shifted: { readonly sent: RangeAt; readonly mapped: RangeAt } };

/**
 * `content` false: the write does not depend on what the cells hold (a format, a chart's range), so a cell changed
 * since base is no stale cell for it.
 */
export function resolveRange(
  m: Mapping,
  r: RangeAt,
  e: Expect | undefined,
  content = true,
): RangeResolved {
  if (m.added.has(r.sheet)) return { ok: true, range: r };
  const sent = sentText(m, r.sheet, areaOf(r));
  const mapped = mapRangeForward(r, m.base, m.view.draft, m.history);
  if (!mapped.ok) return { ok: false, reason: deleted(sent, mapped.op, mapped.draft) };
  const changed = content ? changedSince(m, r) : null;
  if (changed !== null) {
    const now = mapForward(changed.at, m.base, m.view.draft, m.history);
    const at = now.ok ? now.at : changed.at;
    const model = m.view.state.model;
    const sheet = model.sheets.find((s) => s.key === at.sheet);
    if (sheet !== undefined)
      return {
        ok: false,
        reason: {
          code: "stale_cell",
          at: a1(m.view, at.sheet, cellArea(at)),
          base: m.base,
          current: m.view.draft,
          now: shownAt(model, sheet, at),
          by: changed.by,
        },
      };
  }
  const range = mapped.range;
  if (same(range, r)) return { ok: true, range };
  const now = forwardExpect({ view: m.view, base: m.base }, r.sheet, e);
  if (matchesAt(m, r, now, r) && !matchesAt(m, range, now, r))
    return { ok: false, shifted: { sent: r, mapped: range } };
  m.notes.push({
    note: "address_moved",
    sent,
    base: m.base,
    now: a1(m.view, range.sheet, areaOf(range)),
  });
  return { ok: true, range };
}

/** A line named in draft base, where it is now: an insert's place, a delete's line. */
export function resolveLine(
  m: Mapping,
  sheet: SheetKey,
  axis: "rows" | "cols",
  line: number,
):
  | { readonly ok: true; readonly line: number }
  | { readonly ok: false; readonly reason: RefusalReason } {
  if (m.added.has(sheet)) return { ok: true, line };
  const at: CellAt = axis === "rows" ? { sheet, row: line, col: 1 } : { sheet, row: 1, col: line };
  const r = mapForward(at, m.base, m.view.draft, m.history);
  const word = axis === "rows" ? "row" : "column";
  const sheetName = quoteSheet(namesAt(m.view, m.base).get(sheet) ?? String(sheet));
  const name = `${sheetName}!${word} ${line}`;
  if (!r.ok) return { ok: false, reason: deleted(name, r.op, r.draft) };
  const now = axis === "rows" ? r.at.row : r.at.col;
  if (now !== line)
    m.notes.push({
      note: "address_moved",
      sent: name,
      base: m.base,
      now: `${sheetName}!${word} ${now}`,
    });
  return { ok: true, line: now };
}

/** A sheet a tab op names: gone when a later draft deleted it. */
export function resolveSheet(m: Mapping, sheet: SheetKey): RefusalReason | null {
  for (const c of m.history) {
    if (c.draft <= m.base) continue;
    const gone = c.removed.find((x) => x.sheet === sheet);
    if (gone !== undefined)
      return deleted(namesAt(m.view, m.base).get(sheet) ?? String(sheet), gone.op, c.draft);
  }
  return null;
}
