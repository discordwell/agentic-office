// What a connector's end is glued to: a piece and one of its connection sites. An end is taken to be at the site its
// idx names where it is drawn there, else at the site it is drawn at, as decks made without PowerPoint number a
// shape's sites otherwise than its definition; an end drawn at none of them is at the one named, which is where
// PowerPoint puts it once the piece moves, and at its share of the piece's box where the piece has no such site.
import { sitesOf, type Site, type Stood } from "./sites.ts";
import { around, back, pieceSpace, put, seenBox, type Affine, type Point, type Rect } from "./space.ts";

export interface Glue {
  /** The site's number; null for an end that keeps its share of the box. */
  readonly idx: number | null;
  /** The end's share of the piece's own width and height. */
  readonly share: Point;
}

/** An end drawn this close to a site, in EMU, is at it: three hundredths of an inch. */
const AT = 27_432;

const apart = ([x1, y1]: Point, [x2, y2]: Point): number => Math.hypot(x2 - x1, y2 - y1);

/** How an end drawn at `drawn` is glued to the piece `stood`, whose site `idx` it names. */
export function glueOf(stood: Stood, idx: number | null, drawn: Point): Glue {
  const sites = sitesOf(stood);
  const [named, ...near] = [
    sites.find((s) => s.idx === idx),
    ...sites.toSorted((a, b) => apart(a.at, drawn) - apart(b.at, drawn)),
  ];
  const [nearest] = near;
  const there = nearest !== undefined && apart(nearest.at, drawn) <= AT;
  const site = named === undefined || apart(named.at, drawn) > AT ? (there ? nearest : named) : named;
  const { cx, cy } = stood.xfrm;
  const [x, y] = put(back(pieceSpace(stood.xfrm, stood.groups)), drawn);
  return { idx: site?.idx ?? null, share: [cx === 0 ? 0 : x / cx, cy === 0 ? 0 : y / cy] };
}

/** Where a glued end stands on the piece as it stands now, on the slide. */
export function siteOf(stood: Stood, glue: Glue): Omit<Site, "idx"> {
  const site = sitesOf(stood).find((s) => s.idx === glue.idx);
  if (site !== undefined) return site;
  const { cx, cy } = stood.xfrm;
  const m = pieceSpace(stood.xfrm, stood.groups);
  const [x, y] = [glue.share[0] * cx, glue.share[1] * cy];
  const [dx, dy] = [glue.share[0] - 0.5, glue.share[1] - 0.5];
  const out: Point = Math.abs(dx) >= Math.abs(dy) ? [x + Math.sign(dx) * cx, y] : [x, y + Math.sign(dy) * cy];
  return { at: put(m, [x, y]), out: put(m, out) };
}

/** The box a piece covers in the space `into` takes the slide to. */
export function coverOf(stood: Stood, into: Affine): Rect {
  const { l, t, r, b } = seenBox(stood.xfrm, stood.groups);
  return around([put(into, [l, t]), put(into, [r, t]), put(into, [r, b]), put(into, [l, b])]);
}
