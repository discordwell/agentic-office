// mapForward: an address named in draft `from`, through each later draft's line shifts, to its place in draft `to`.
// A cell on a line a delete took, or on a sheet a delete took, is gone, with the op and the draft that took it. A
// range shrinks and grows by the area rule and is gone only when it loses every line. A delete that a revert in the
// same walk took back never happened (restored.ts).
import type { DraftCoordinates, Mapped, MappedRange } from "@agentic-office/contracts";
import type { CellAt, DraftRev, OpId, RangeAt, SheetKey } from "@agentic-office/types";
import { uncrossed } from "./restored.ts";
import { shiftSpan } from "./span.ts";

/** The drafts after `from` through `to`, in the order they were made. */
function between(
  history: readonly DraftCoordinates[],
  from: DraftRev,
  to: DraftRev,
): readonly DraftCoordinates[] {
  return uncrossed(
    history.filter((h) => h.draft > from && h.draft <= to).sort((a, b) => a.draft - b.draft),
  );
}

/** The op of the draft that took the sheet, or null when the draft kept it. */
function removalOp(h: DraftCoordinates, sheet: SheetKey): OpId | null {
  return h.removed.find((r) => r.sheet === sheet)?.op ?? null;
}

export function mapForward(
  at: CellAt,
  from: DraftRev,
  to: DraftRev,
  history: readonly DraftCoordinates[],
): Mapped {
  let { row, col } = at;
  let moved = false;
  for (const h of between(history, from, to)) {
    const gone = removalOp(h, at.sheet);
    if (gone !== null) return { ok: false, why: "sheet_deleted", op: gone, draft: h.draft };
    for (const s of h.shifts) {
      if (s.sheet !== at.sheet) continue;
      const line = s.axis === "row" ? row : col;
      if (line < s.at) continue;
      if (s.delta < 0 && line < s.at - s.delta)
        return { ok: false, why: "line_deleted", op: s.op, draft: h.draft };
      if (s.axis === "row") row += s.delta;
      else col += s.delta;
      moved = true;
    }
  }
  return { ok: true, at: { sheet: at.sheet, row, col }, moved };
}

export function mapRangeForward(
  r: RangeAt,
  from: DraftRev,
  to: DraftRev,
  history: readonly DraftCoordinates[],
): MappedRange {
  let range = r;
  for (const h of between(history, from, to)) {
    const gone = removalOp(h, r.sheet);
    if (gone !== null) return { ok: false, why: "sheet_deleted", op: gone, draft: h.draft };
    for (const s of h.shifts) {
      if (s.sheet !== r.sheet) continue;
      const c = { ...s, grow: null };
      const span =
        s.axis === "row"
          ? shiftSpan(range.top, range.bottom, c)
          : shiftSpan(range.left, range.right, c);
      if (span === null) return { ok: false, why: "line_deleted", op: s.op, draft: h.draft };
      range =
        s.axis === "row"
          ? { ...range, top: span[0], bottom: span[1] }
          : { ...range, left: span[0], right: span[1] };
    }
  }
  return { ok: true, range };
}
