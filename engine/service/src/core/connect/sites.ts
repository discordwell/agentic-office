// Where a connector is glued to a piece: the piece's connection sites on the slide, numbered as a:stCxn and a:endCxn
// number them (idx, the order of its definition's list, ECMA-376 Part 1, 20.1.9.9 and 20.1.9.10), each with the way a
// line leaves it. A preset shape's come from its definition (presets.generated.json, written by
// scripts/connection-sites.ts), a drawn one's from its own list; a picture, a table, a chart and a shape with none
// have the middles of their four sides, as a rectangle has.
import type { PieceModel, Xfrm } from "../pml/index.ts";
import { sitesIn, TURN, type LocalSite, type SiteForm } from "./guides.ts";
import presets from "./presets.generated.json" with { type: "json" };
import { pieceSpace, put, type Affine, type Point } from "./space.ts";

/** A quarter turn clockwise from the right: 0 right, 1 down, 2 left, 3 up. */
export type Way = 0 | 1 | 2 | 3;

/** A piece at the place a save gives it, and the transforms of the groups that hold it, innermost first. */
export interface Stood {
  readonly piece: PieceModel;
  readonly xfrm: Xfrm;
  readonly groups: readonly Xfrm[];
}

export interface Site {
  readonly idx: number;
  /** On the slide. */
  readonly at: Point;
  /** A point a step out along the way a line leaves it, on the slide. */
  readonly out: Point;
}

const RECTANGLE: SiteForm = { cxn: [["3cd4", "hc", "t"], ["cd2", "l", "vc"], ["cd4", "hc", "b"], ["0", "r", "vc"]] };
const PRESETS = presets as unknown as Readonly<Record<string, SiteForm | undefined>>;

const formOf = (p: PieceModel): SiteForm =>
  (p.geometry === "custom" ? p.ownSites : PRESETS[p.geometry ?? "rect"]) ?? RECTANGLE;

/** The nearest side's way out of a box at one of its points: a drawn shape's list gives its sites no true angle. */
function sideAngle(s: LocalSite, w: number, h: number): number {
  const [x, y] = [w === 0 ? 0 : s.x / w - 0.5, h === 0 ? 0 : s.y / h - 0.5];
  if (Math.abs(x) >= Math.abs(y)) return x >= 0 ? 0 : TURN / 2;
  return y >= 0 ? TURN / 4 : (TURN * 3) / 4;
}

/** How far out a site's `out` stands: far enough that no rounding turns it. */
const STEP = 914_400;

function siteAt(m: Affine, s: LocalSite, idx: number, angle: number): Site {
  const r = (angle / TURN) * 2 * Math.PI;
  return { idx, at: put(m, [s.x, s.y]), out: put(m, [s.x + Math.cos(r) * STEP, s.y + Math.sin(r) * STEP]) };
}

/** A piece's connection sites; none on a group, whose members have their own, or on another connector. */
export function sitesOf({ piece, xfrm, groups }: Stood): Site[] {
  if (piece.kind === "group" || piece.kind === "connector") return [];
  const m = pieceSpace(xfrm, groups);
  return sitesIn(formOf(piece), piece.adjusts ?? {}, xfrm.cx, xfrm.cy).map((s, idx) =>
    siteAt(m, s, idx, piece.geometry === "custom" ? sideAngle(s, xfrm.cx, xfrm.cy) : s.angle),
  );
}

/** The way from one point to another, as the nearest quarter turn. */
export function wayOf([x1, y1]: Point, [x2, y2]: Point): Way {
  const quarter = Math.round(Math.atan2(y2 - y1, x2 - x1) / (Math.PI / 2));
  return (((quarter % 4) + 4) % 4) as Way;
}
