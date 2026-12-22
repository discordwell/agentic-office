// A read's windows over its pages: as many whole pages as fit the budget, else the first page cut after a unit, a
// field, block or note, with the call that reads on from the unit after it. Each window is sized by rendering it in
// the arm.
import type {
  PdfFooter,
  PdfProjection,
  PdfReadInput,
  PdfViewSwitches,
} from "@agentic-office/contracts";
import { renderPdfProjection } from "@agentic-office/contracts/pdf-view";
import type { AnchorId } from "@agentic-office/types";
import type { ReadPieces } from "./views.ts";

export interface WindowContext {
  readonly arm: PdfViewSwitches;
  readonly budgetChars: number;
  readonly render: Parameters<typeof renderPdfProjection>[3];
}
export type Window = { projection: PdfProjection; text: string };

/** The window's text when it fits the budget whole, else null. */
export const fits = (p: PdfProjection, ctx: WindowContext): string | null => {
  const text = renderPdfProjection(p, ctx.arm, Number.MAX_SAFE_INTEGER, ctx.render);
  return text.length <= ctx.budgetChars ? text : null;
};

/** Which units of a page a window prints, in print order: its fields, then its blocks, then its notes. */
export interface Kinds {
  readonly fields: boolean;
  readonly blocks: boolean;
  readonly notes: boolean;
}
export const FIELDS: Kinds = { fields: true, blocks: false, notes: false };
export const BLOCKS: Kinds = { fields: false, blocks: true, notes: true };
export const NOTES: Kinds = { fields: false, blocks: false, notes: true };

export function unitsOf(pieces: ReadPieces, page: number, k: Kinds): AnchorId[] {
  return [
    ...(k.fields
      ? pieces.fields.filter((f) => f.line.page === page).map((f) => f.line.anchor)
      : []),
    ...(k.blocks ? (pieces.pages[page - 1]?.blocks ?? []).map((b) => b.anchor) : []),
    ...(k.notes ? pieces.notes.filter((n) => n.page === page).map((n) => n.anchor) : []),
  ];
}

/** A read's windows over its pages: whole pages while any fit, else the first page cut after a unit. */
export interface Walk {
  readonly pages: readonly number[];
  /** The fewest whole pages a window holds: none after a whole read's form. */
  readonly min: 0 | 1;
  readonly kinds: Kinds;
  /** The window of the shown pages, leaving out `omit`. */
  readonly make: (
    shown: readonly number[],
    omit: ReadonlySet<AnchorId>,
    cut: PdfFooter["cut"],
    next: PdfReadInput | null,
  ) => PdfProjection;
  /** The call for the pages after the shown ones; null when none is left. */
  readonly after: (rest: readonly number[]) => PdfReadInput | null;
  /** The call that reads on from a unit of the walk's first page; none for the page list, whose lines hold no unit. */
  readonly from?: (at: AnchorId) => PdfReadInput;
}

function search(
  lo: number,
  hi: number,
  at: (k: number) => PdfProjection,
  ctx: WindowContext,
): Window | null {
  let best: Window | null = null;
  while (lo <= hi) {
    const mid = Math.floor((lo + hi) / 2);
    const p = at(mid);
    const text = fits(p, ctx);
    if (text === null) hi = mid - 1;
    else {
      best = { projection: p, text };
      lo = mid + 1;
    }
  }
  return best;
}

/** The walk's first window, leaving out `skip`, the units before a read's `from`. */
export function fit(
  pieces: ReadPieces,
  ctx: WindowContext,
  w: Walk,
  skip: ReadonlySet<AnchorId>,
): Window {
  const whole = (k: number): PdfProjection =>
    w.make(w.pages.slice(0, k), skip, null, w.after(w.pages.slice(k)));
  // Without a budget every page fits, and no smaller window is tried.
  const least = Number.isFinite(ctx.budgetChars) ? w.min : w.pages.length;
  const best = search(least, w.pages.length, whole, ctx);
  if (best !== null) return best;
  const first = w.pages[0];
  const units =
    first === undefined ? [] : unitsOf(pieces, first, w.kinds).filter((u) => !skip.has(u));
  const cutAt = (keep: number): PdfProjection => {
    const last = units[keep - 1];
    const on = units[keep];
    if (first === undefined || last === undefined || on === undefined || w.from === undefined)
      return whole(1);
    return w.make(
      [first],
      new Set([...skip, ...units.slice(keep)]),
      { page: first, after: last },
      w.from(on),
    );
  };
  const cut = search(1, units.length - 1, cutAt, ctx);
  if (cut !== null) return cut;
  // Not one unit fits beside the header: the renderer cuts the window, and its END line says so.
  const one = units.length > 1 ? cutAt(1) : whole(1);
  return { projection: one, text: renderPdfProjection(one, ctx.arm, ctx.budgetChars, ctx.render) };
}
