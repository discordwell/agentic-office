// The anchored rule. A conditional-format or validation formula is written for the top-left cell of its range, a
// calculated column's for its first data row. When a delete takes that cell, the plain shifter would break the
// formula's own reference. So the formula is first translated, as fill does, to the cell that will be the anchor
// after the op, and then shifted: F5>0.1 on F5:F211 with row 5 deleted gives F5>0.1 on F5:F210.
// New lines part the cells on their two sides, and a rule has one formula for both: A3<>A2, put in between the two,
// would read a row further in every row. So an insert's is that of the cells most of which read it alike.
import type { Area } from "@agentic-office/types";
import { shiftTokens, type FormulaSite, type LineChange, type Shifted } from "./shift.ts";
import type { Tokens } from "./syntax.ts";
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
 * The line of `ranges` whose cell an insert's formula is taken from: the first of the lines that lie, with all that the
 * formula reads from them, the same way about the new ones, where these are the most.
 */
function commonLine(tokens: Tokens, from: number, ranges: readonly Area[], { axis, at }: LineChange): number {
  const away = tokens.list.flatMap((t) => {
    if (t.kind !== "ref" || t.prefix !== null || (t.target.kind !== "cell" && t.target.kind !== "area")) return [];
    const corners = t.target.kind === "cell" ? [t.target.a] : [t.target.a, t.target.b];
    return corners.flatMap((c) => (c[axis].abs ? [] : [c[axis].n - from]));
  });
  const spans = ranges.map((r) => (axis === "row" ? ([r.top, r.bottom] as const) : ([r.left, r.right] as const)));
  const cuts = [...new Set([at, ...away.map((n) => at - n)])].toSorted((a, b) => a - b);
  const alike = [-Infinity, ...cuts].map((lo, k) => {
    const held = spans.map(([a, z]) => [Math.max(a, lo), Math.min(z, (cuts[k] ?? Infinity) - 1)] as const).filter(([a, z]) => a <= z);
    return { first: held[0]?.[0] ?? from, lines: held.reduce((n, [a, z]) => n + z - a + 1, 0) };
  });
  const most = Math.max(...alike.map((x) => x.lines));
  return alike.find((x) => x.lines === most)?.first ?? from;
}

/**
 * A formula written for `anchor`, the top-left cell of `ranges` on `site.host`, after `change`. Read from the new
 * anchor, a reference that still names a deleted cell is broken. After an insert it is written for `lands`, the cell
 * its ranges start at then, which is the old one moved where they did not grow to take the new lines in.
 */
export function shiftAnchored(
  stored: string,
  anchor: CellPos,
  ranges: readonly Area[],
  site: FormulaSite,
  change: LineChange,
  lands?: CellPos,
): Shifted | { readonly ok: false; readonly why: "gone" } {
  const t = tokenizeFormula(stored);
  if (!t.ok) return { ok: false, why: "unparsed" };
  if (change.sheet !== site.host) return shiftTokens(t.tokens, site, change);
  if (change.delta > 0) return inserted(t.tokens, anchor, ranges, site, change, lands);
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

const onLine = (cell: CellPos, axis: LineChange["axis"], n: number): CellPos => ({ ...cell, [axis]: n });
const pushed = (n: number, { at, delta }: LineChange): number => (n < at ? n : n + delta);

/** After an insert: the formula as the cell on the common line reads it, moved with that cell, and written for the first. */
function inserted(tokens: Tokens, anchor: CellPos, ranges: readonly Area[], site: FormulaSite, change: LineChange, lands?: CellPos): Shifted {
  const { axis } = change;
  const by = (from: number): Shifted | null => {
    const read = tokenizeFormula(translateTokens(tokens, anchor, onLine(anchor, axis, from)).text);
    const shifted = read.ok ? shiftTokens(read.tokens, site, change) : null;
    if (shifted?.ok !== true) return shifted;
    const again = tokenizeFormula(shifted.text);
    const home = lands ?? onLine(anchor, axis, pushed(anchor[axis], change));
    const back = again.ok ? translateTokens(again.tokens, onLine(anchor, axis, pushed(from, change)), home) : null;
    return back === null || back.offGrid > 0 ? null : { ...shifted, text: back.text, changed: back.text !== tokens.text };
  };
  return by(commonLine(tokens, anchor[axis], ranges, change)) ?? by(anchor[axis]) ?? shiftTokens(tokens, site, change);
}
