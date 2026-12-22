// A connection site by the side of its piece a person names it by: top, right, bottom, left, or a corner, `top left`.
import { sitesOf, type Site, type Stood } from "./sites.ts";
import { seenBox } from "./space.ts";

export type Side = "top" | "right" | "bottom" | "left" | "top left" | "top right" | "bottom left" | "bottom right";
export const SIDES: readonly Side[] = [
  "top",
  "right",
  "bottom",
  "left",
  "top left",
  "top right",
  "bottom left",
  "bottom right",
];

/** The part of a box's width or height at each end that counts as that side: an ellipse's slanted sites are corners. */
const EDGE = 0.2;

/** Where on the piece's box a site is; null for one inside it, as at a plaque's middle. */
function sideAt(stood: Stood, s: Site): Side | null {
  const { l, t, r, b } = seenBox(stood.xfrm, stood.groups);
  const of = (v: number, from: number, to: number): -1 | 0 | 1 => {
    const share = to === from ? 0.5 : (v - from) / (to - from);
    return share < EDGE ? -1 : share > 1 - EDGE ? 1 : 0;
  };
  const [x, y] = [of(s.at[0], l, r), of(s.at[1], t, b)];
  const [across, down] = [x < 0 ? "left" : x > 0 ? "right" : "", y < 0 ? "top" : y > 0 ? "bottom" : ""];
  return (`${down} ${across}`.trim() || null) as Side | null;
}

/** The site at a side of a piece: the one that faces that way nearest the side's middle; null where it has none. */
export function siteAtSide(stood: Stood, side: Side): Site | null {
  const { l, t, r, b } = seenBox(stood.xfrm, stood.groups);
  const [mx, my] = [(l + r) / 2, (t + b) / 2];
  const off = (s: Site): number => Math.min(Math.abs(s.at[0] - mx), Math.abs(s.at[1] - my));
  const [site] = sitesOf(stood)
    .filter((s) => sideAt(stood, s) === side)
    .sort((a, c) => off(a) - off(c));
  return site ?? null;
}

/** The side a person names the site `idx` by; null where that side's word is another site's. */
export function sideOf(stood: Stood, idx: number | null): Side | null {
  const site = sitesOf(stood).find((s) => s.idx === idx);
  const side = site === undefined ? null : sideAt(stood, site);
  return side !== null && siteAtSide(stood, side)?.idx === idx ? side : null;
}
