// What a slide's connectors join: each end's piece and the site it is glued at. Two pieces with one shape id, as decks
// made without PowerPoint have, are told apart by where the end is drawn.
import type { PieceModel, Xfrm } from "../pml/index.ts";
import type { Emu } from "@agentic-office/types";
import { glueOf, siteOf, type Glue } from "./glue.ts";
import { drawnPath } from "./path.ts";
import type { Stood } from "./sites.ts";
import type { Point } from "./space.ts";

/** An end glued to a piece of the slide. */
export interface Tie {
  readonly on: Stood;
  readonly glue: Glue;
}

const NO_TURN = { rot: 0, flipH: false, flipV: false, child: null } as const;

/** A piece's own transform, or the place its layout gives it; null for one with no place. */
export function ownXfrm(p: PieceModel): Xfrm | null {
  if (p.xfrm !== null) return p.xfrm;
  if (p.boxFrom === "none") return null;
  return { x: p.box.x, y: p.box.y, cx: p.box.w as Emu, cy: p.box.h as Emu, ...NO_TURN };
}

/** Each piece of a slide where it stands, a group's members after it. */
export function stoodOf(pieces: readonly PieceModel[], groups: readonly Xfrm[] = []): Stood[] {
  return pieces.flatMap((piece) => {
    const xfrm = ownXfrm(piece);
    return xfrm === null ? [] : [{ piece, xfrm, groups }, ...stoodOf(piece.children, [xfrm, ...groups])];
  });
}

const off = (on: Stood, glue: Glue, [x, y]: Point): number => {
  const { at } = siteOf(on, glue);
  return Math.hypot(at[0] - x, at[1] - y);
};

/** The piece and site an end is glued to, `drawn` where it is drawn; null for a loose one or one whose piece is gone. */
export function tieOf(c: Stood, which: "start" | "end", all: readonly Stood[], drawn: Point): Tie | null {
  const id = c.piece.connector?.[which] ?? null;
  const idx = c.piece.connector?.[`${which}Site`] ?? null;
  if (id === null) return null;
  const [tie] = all
    .filter((p) => p.piece.fileId === id && p.piece.kind !== "connector" && p.piece.kind !== "group")
    .map((on) => ({ on, glue: glueOf(on, idx, drawn) }))
    .sort((a, b) => off(a.on, a.glue, drawn) - off(b.on, b.glue, drawn));
  return tie ?? null;
}

/** A connector where it stands: its points on the slide, and what its two ends are glued to. */
export interface Joined {
  readonly c: Stood;
  readonly path: readonly Point[];
  readonly start: Tie | null;
  readonly end: Tie | null;
}

export function joinedOn(all: readonly Stood[]): Joined[] {
  return all
    .filter(({ piece }) => piece.connector !== null)
    .map((c) => {
      const path = drawnPath(c.piece, c.xfrm, c.groups);
      const [from, to]: readonly [Point, Point] = [path[0] ?? [0, 0], path.at(-1) ?? [0, 0]];
      return { c, path, start: tieOf(c, "start", all, from), end: tieOf(c, "end", all, to) };
    });
}
