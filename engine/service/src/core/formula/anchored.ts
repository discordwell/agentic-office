// The anchored rule. A conditional-format or validation formula is written for the top-left cell of its range, a
// calculated column's for its first data row. When a delete takes that cell, the plain shifter would break the
// formula's own reference. So the formula is first translated, as fill does, to the cell that will be the anchor
// after the op, and then shifted: F5>0.1 on F5:F211 with row 5 deleted gives F5>0.1 on F5:F210.
import type { Area } from "@agentic-office/types";
import { shiftTokens, type FormulaSite, type LineChange, type Shifted } from "./shift.ts";
import { tokenizeFormula } from "./tokens.ts";
import { translateTokens, type CellPos } from "./translate.ts";

/** The first line of [lo, hi] that a delete of `change` keeps, or null when it takes them all. */
function firstKept(lo: number, hi: number, change: LineChange): number | null {
  const last = change.at - change.delta - 1;
  if (change.delta > 0 || lo < change.at || lo > last) return lo;
  return last + 1 <= hi ? last + 1 : null;
}

/**
 * The cell, in coordinates before the op, that anchors the formula after it: the anchor itself when it stays, else
 * the first cell the op keeps of the ranges in their order. null: the op deletes every cell of them.
 */
export function anchorAfter(
  anchor: CellPos,
  ranges: readonly Area[],
  change: LineChange,
): CellPos | null {
  const line = change.axis === "row" ? anchor.row : anchor.col;
  if (firstKept(line, line, change) !== null) return anchor;
  for (const r of ranges) {
    const kept =
      change.axis === "row"
        ? firstKept(r.top, r.bottom, change)
        : firstKept(r.left, r.right, change);
    if (kept !== null)
      return change.axis === "row" ? { row: kept, col: r.left } : { row: r.top, col: kept };
  }
  return null;
}

/**
 * A formula written for `anchor`, the top-left cell of `ranges` on `site.host`, after `change`. Read from the new
 * anchor, a reference that still names a deleted cell is broken.
 */
export function shiftAnchored(
  stored: string,
  anchor: CellPos,
  ranges: readonly Area[],
  site: FormulaSite,
  change: LineChange,
): Shifted | { readonly ok: false; readonly why: "gone" } {
  const t = tokenizeFormula(stored);
  if (!t.ok) return { ok: false, why: "unparsed" };
  if (change.sheet !== site.host) return shiftTokens(t.tokens, site, change);
  const to = anchorAfter(anchor, ranges, change);
  if (to === null) return { ok: false, why: "gone" };
  const moved = translateTokens(t.tokens, anchor, to);
  const again = tokenizeFormula(moved.text);
  if (!again.ok) return { ok: false, why: "unparsed" };
  const shifted = shiftTokens(again.tokens, site, change);
  if (!shifted.ok) return shifted;
  // Spans of `broken` index the translated text; one moved off the sheet breaks the whole formula.
  const off = moved.offGrid === 0 ? [] : [{ span: [0, stored.length] as const, text: stored }];
  return { ...shifted, changed: shifted.text !== stored, broken: [...shifted.broken, ...off] };
}
