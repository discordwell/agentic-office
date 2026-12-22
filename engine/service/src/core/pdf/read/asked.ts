// Which boxes that stand by themselves, sharing no side with another, a page prints for answers. A form asks for each:
// by words that end in a colon, by words close beside it, by words that start where the box under them starts, or by a
// row or a column of its like. A box that is none of these, as a building on a plan under its name, is a place only on
// a page where most of what could take an answer is asked for.
import type { Rect } from "@agentic-office/types";
import { SLACK } from "./cells.ts";

export interface LoneBox {
  readonly rect: Rect;
  /** The nearest words left of it, level with it, and where they end. */
  readonly beside: { readonly text: string; readonly size: number; readonly end: number } | null;
  /** The line just above it, and where that starts. */
  readonly above: { readonly text: string; readonly size: number; readonly start: number } | null;
}

/** A box beside its words stands at most this many of their sizes away from them. */
const AWAY = 10;

const near = (a: number, b: number): boolean => Math.abs(a - b) <= SLACK;
const asks = (text: string | undefined): boolean => /[:?]\s*\*?$/u.test(text ?? "");

/** A box of the same size in line with `r`, beside it or under it. */
const like = (r: Rect, o: Rect): boolean =>
  o !== r &&
  near(o.x1 - o.x0, r.x1 - r.x0) &&
  near(o.bottom - o.top, r.bottom - r.top) &&
  (near(o.x0, r.x0) || near(o.top, r.top));

function askedFor({ rect: r, beside, above }: LoneBox, all: readonly LoneBox[]): boolean {
  if (asks(beside?.text) || asks(above?.text)) return true;
  if (beside !== null && r.x0 - beside.end <= AWAY * beside.size) return true;
  // Under its words, or one of a row, a form's box is wider than it is high.
  if (r.bottom - r.top > r.x1 - r.x0) return false;
  return (
    (above !== null && Math.abs(above.start - r.x0) <= above.size) ||
    ((beside !== null || above !== null) && all.some((o) => like(r, o.rect)))
  );
}

/** The boxes of `all` that are places for answers; `others`: the page's other places. */
export function askedBoxes(all: readonly LoneBox[], others: number): ReadonlySet<Rect> {
  const asked = all.filter((b) => askedFor(b, all));
  const rest = all.length - asked.length;
  return new Set((asked.length + others > rest ? all : asked).map((b) => b.rect));
}
