// The place nearest a slide's corner that a small picture can take clear of what the slides draw and of their layouts'
// own places: at the top right, else the bottom right, else the left corners, in line with the slides' content, else
// nearer the slide's edges; as large as it was asked, else smaller to half its size and no less than a quarter of an inch.
// At the foot it stands on the line of the footer and the number, beside them.
import type { InchBox } from "@agentic-office/service/ao/deck";

export interface Room {
  readonly w: number;
  readonly h: number;
  /** The left and right edges of the slides' content, which a picture lines up with. */
  readonly left: number;
  readonly right: number;
  /** The middle of the footer's and the number's line; null for a deck with neither. */
  readonly foot: number | null;
  /** The boxes to keep clear of. */
  readonly taken: readonly InchBox[];
}

export interface Free {
  readonly box: InchBox;
  readonly corner: "top right" | "bottom right" | "top left" | "bottom left";
}

/** Kept between the picture and what stands beside it. */
const GAP = 0.08;
/** Kept to the slide's top and bottom, in line with its content; and to every edge of it, where that leaves no room. */
const EDGE = 0.15;
const OUTER = 0.1;
const SIZES = [1, 0.9, 0.8, 0.7, 0.6, 0.5];
/** No side of a picture made smaller is under this: a logo there says nothing. */
const LEAST = 0.25;
/** How far from its corner's edge a picture still stands in that corner, as a share of the slide's width. */
const REACH = 0.4;

const clear = (b: InchBox, taken: readonly InchBox[]): boolean =>
  taken.every(
    (t) =>
      b.x + b.w + GAP <= t.x + 0.001 ||
      t.x + t.w + GAP <= b.x + 0.001 ||
      b.y + b.h + GAP <= t.y + 0.001 ||
      t.y + t.h + GAP <= b.y + 0.001,
  );

/** The first clear x from the corner's edge inwards: at the edge, else beside each thing that stands in the row. */
function along(r: Room, y: number, w: number, h: number, right: boolean): number | null {
  const row = r.taken.filter((t) => y + h + GAP > t.y && t.y + t.h + GAP > y);
  const reach = r.w * REACH;
  const starts = right
    ? [r.right - w, ...row.map((t) => t.x - GAP - w)].filter((x) => x >= r.right - reach)
    : [r.left, ...row.map((t) => t.x + t.w + GAP)].filter((x) => x + w <= r.left + reach);
  const sorted = starts.sort((a, b) => (right ? b - a : a - b));
  return sorted.find((x) => x >= 0 && x + w <= r.w && clear({ x, y, w, h }, row)) ?? null;
}

/** The first corner clear for a picture of the size, `edge` from the slide's top and bottom. */
function cornerFor(w: number, h: number, r: Room, edge: number): Free | null {
  const low = Math.min(r.h - edge - h, r.foot === null ? Infinity : r.foot - h / 2);
  for (const corner of ["top right", "bottom right", "top left", "bottom left"] as const) {
    const y = corner.startsWith("top") ? edge : low;
    const x = along(r, y, w, h, corner.endsWith("right"));
    if (x !== null) return { box: { x, y, w, h }, corner };
  }
  return null;
}

export function freePlace(size: { readonly w: number; readonly h: number }, r: Room): Free | null {
  for (const share of SIZES) {
    const [w, h] = [size.w * share, size.h * share];
    if (share < 1 && Math.min(w, h) < LEAST) break;
    const place =
      cornerFor(w, h, r, EDGE) ?? cornerFor(w, h, { ...r, left: OUTER, right: r.w - OUTER }, OUTER);
    if (place !== null) return place;
  }
  return null;
}
