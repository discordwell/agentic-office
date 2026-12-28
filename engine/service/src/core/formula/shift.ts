// The formula shifter, Excel's rules for an insert or a delete of rows or columns on one sheet. A reference at or
// past the line moves. A range that spans the line grows, one that starts at it moves, and one that ends just above
// it stays. A delete shrinks a range that keeps some of its lines; a reference that keeps none becomes #REF!, which
// the op refuses before it writes. "$" does not matter here. Whole columns ignore row edits and whole rows ignore
// column edits. Names, structured references and other workbooks never move. A 3D reference over the sheet refuses
// the op.
import { MAX_COLS, MAX_ROWS, type SheetKey } from "@agentic-office/types";
import { moveTarget, ordered, type AxisRule } from "./move.ts";
import { printWith, refText, type RefToken } from "./print.ts";
import { BROKEN } from "./translate.ts";
import type { Tokens } from "./syntax.ts";
import { tokenizeFormula } from "./tokens.ts";
import type { SheetNames, Span } from "./types.ts";

/** delta > 0: delta lines inserted before line `at`. delta < 0: -delta lines deleted from line `at` onward. */
export interface LineChange {
  readonly sheet: SheetKey;
  readonly axis: "row" | "col";
  readonly at: number;
  readonly delta: number;
  /** Of a change of rows: whether what stands over these columns moves with it, as one of two lists side by side may alone. Left out, all does. */
  readonly moves?: (left: number, right: number) => boolean;
  /** A reference over several sheets, "Jan:Mar!B2", stays as it is written, as Excel leaves it where one of them changes; without it, it refuses the change. */
  readonly keepsSpans?: true;
}
/** Tab order, for a 3D reference's span of sheets. */
export interface SheetOrder extends SheetNames {
  position(key: SheetKey): number | null;
}
export interface FormulaSite {
  /** The sheet a reference with no sheet name points into. */
  readonly host: SheetKey;
  readonly sheets: SheetOrder;
}
export interface BrokenRef {
  readonly span: Span;
  /** The reference as it was written. */
  readonly text: string;
}
export type Shifted =
  | {
      readonly ok: true;
      readonly text: string;
      readonly changed: boolean;
      /** Each reference that became #REF!. Any one of them refuses the op (would_break_references). */
      readonly broken: readonly BrokenRef[];
    }
  | { readonly ok: false; readonly why: "three_d_reference"; readonly span: Span }
  | { readonly ok: false; readonly why: "unparsed" };

type Pair = readonly [number, number];

function inserted(p: number, q: number, at: number, d: number, max: number): Pair | null | "same" {
  if (q < at) return "same";
  const np = p >= at ? p + d : p;
  const nq = Math.min(q + d, max);
  if (np > max) return null;
  return np === p && nq === q ? "same" : [np, nq];
}

function deleted(p: number, q: number, at: number, n: number): Pair | null | "same" {
  const last = at + n - 1;
  if (q < at) return "same";
  const np = p > last ? p - n : p >= at ? at : p;
  const nq = q > last ? q - n : at - 1;
  return np > nq ? null : [np, nq];
}

function rule(change: LineChange): AxisRule {
  const max = change.axis === "row" ? MAX_ROWS : MAX_COLS;
  return (axis, a, b) => {
    if (axis !== change.axis) return "same";
    const [lo, hi] = ordered(a, b);
    const moved =
      change.delta > 0
        ? inserted(lo.n, hi.n, change.at, change.delta, max)
        : deleted(lo.n, hi.n, change.at, -change.delta);
    if (moved === null || moved === "same") return moved;
    return [
      { n: moved[0], abs: lo.abs },
      { n: moved[1], abs: hi.abs },
    ];
  };
}

export type Placement = "here" | "elsewhere" | { readonly why: "three_d_reference" | "unparsed" };

/** Whether a reference points into the changed sheet. */
export function placement(t: RefToken, site: FormulaSite, change: LineChange): Placement {
  const p = t.prefix;
  if (t.target.kind === "error" || (p !== null && p.book !== null)) return "elsewhere";
  if (p === null) return site.host === change.sheet ? "here" : "elsewhere";
  // A sheet the workbook does not have, and the one of whoever uses a name (!A1), are not the one that changes.
  const first = p.first === null ? null : site.sheets.key(p.first);
  if (first === null) return p.last === null ? "elsewhere" : { why: "unparsed" };
  if (p.last === null) return first === change.sheet ? "here" : "elsewhere";
  const last = site.sheets.key(p.last);
  const x = site.sheets.position(first);
  const y = last === null ? null : site.sheets.position(last);
  const z = site.sheets.position(change.sheet);
  if (x === null || y === null || z === null) return { why: "unparsed" };
  return change.keepsSpans !== true && z >= Math.min(x, y) && z <= Math.max(x, y) ? { why: "three_d_reference" } : "elsewhere";
}

export function shiftTokens(tokens: Tokens, site: FormulaSite, change: LineChange): Shifted {
  const move = rule(change);
  const broken: BrokenRef[] = [];
  let changed = false;
  let refused: Extract<Shifted, { ok: false }> | null = null;
  const text = printWith(tokens, (t) => {
    const where = placement(t, site, change);
    if (where === "elsewhere" || refused !== null) return null;
    if (where !== "here") {
      refused =
        where.why === "unparsed"
          ? { ok: false, why: "unparsed" }
          : { ok: false, why: where.why, span: [t.start, t.end] };
      return null;
    }
    const { target } = t;
    const [left, right] = target.kind === "cell" ? [target.a.col.n, target.a.col.n] : target.kind === "area" ? [target.a.col.n, target.b.col.n] : [1, MAX_COLS];
    if (change.moves?.(Math.min(left, right), Math.max(left, right)) === false) return null;
    const moved = moveTarget(target, move);
    if (moved === "same") return null;
    changed = true;
    if (moved === null)
      broken.push({ span: [t.start, t.end], text: tokens.text.slice(t.start, t.end) });
    return refText(t.prefix, moved ?? BROKEN);
  });
  return refused ?? { ok: true, text, changed, broken };
}

/** `stored` after `change`, for a formula on `site.host`. */
export function shiftFormula(stored: string, site: FormulaSite, change: LineChange): Shifted {
  const t = tokenizeFormula(stored);
  return t.ok ? shiftTokens(t.tokens, site, change) : { ok: false, why: "unparsed" };
}
