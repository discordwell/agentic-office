// What a place op must leave true: no piece wholly off the slide; a member inside its group's box; and every
// connector with both of its ends where it joins them. A connector names its ends' shape ids, and the core does not
// reroute one (`connector_reroute`), so a connector and the pieces it joins move together by one offset or not at
// all, and none of them is resized.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, Box, Emu } from "@agentic-office/types";
import { inches } from "@agentic-office/types";
import { pieceAt, type PieceModel, type SlideModel, type Xfrm } from "../../pml/index.ts";
import { forward, inside, type Placed } from "./frame.ts";
import type { Item } from "./place.ts";
import { anchorAt, boxText } from "./targets.ts";
import type { LookWork } from "./work.ts";

export function offSlide(w: LookWork, items: readonly Item[]): RefusalReason | null {
  const { cx, cy } = w.state.deck.size;
  for (const i of items) {
    const b = forward(i.placed);
    if (b.x >= cx || b.y >= cy || b.x + b.w <= 0 || b.y + b.h <= 0)
      return {
        code: "would_leave_slide",
        anchor: i.u.anchor,
        box: boxText(b),
        slide: `${inches(cx)} × ${inches(cy)} in`,
      };
  }
  return null;
}

/**
 * How far past which edges of the group's box a member would sit, each with the place along that axis that keeps it
 * inside, or that it is larger than the box.
 */
function pastEdges(b: Box, g: Box): string {
  if (b.w > g.w || b.h > g.h) return `larger than the group's box, at ${boxText(b)}`;
  const sides: [string, number, string][] = [
    ["left", g.x - b.x, `x ${inches(g.x)} at least`],
    ["top", g.y - b.y, `y ${inches(g.y)} at least`],
    ["right", b.x + b.w - (g.x + g.w), `x ${inches((g.x + g.w - b.w) as Emu)} at most`],
    ["bottom", b.y + b.h - (g.y + g.h), `y ${inches((g.y + g.h - b.h) as Emu)} at most`],
  ];
  return sides
    .filter(([, by]) => by > 0)
    .map(
      ([side, by, fits]) =>
        `${inches(by as Emu)} in past its ${side} edge (${fits} keeps it inside)`,
    )
    .join(" and ");
}

function outsideGroup(w: LookWork, items: readonly Item[]): RefusalReason | null {
  for (const i of items) {
    if (i.u.kind !== "member") continue;
    const up = i.u.path.slice(0, -1);
    const group = pieceAt(i.u.slide.pieces, up);
    const anchor = anchorAt(w, i.u.slide, up);
    const b = forward(i.placed);
    if (group === null || anchor === null || inside(b, group.box)) continue;
    return {
      code: "outside_group_box",
      anchor: i.u.anchor,
      group: anchor,
      groupBox: boxText(group.box),
      past: pastEdges(b, group.box),
    };
  }
  return null;
}

/** A copy's guards (place-copy.ts): on the slide, and inside the group of the piece it copies, unless that `grown`. */
export function copyGuards(
  w: LookWork,
  of: Item,
  placed: Placed,
  grown: Xfrm | null,
): RefusalReason | null {
  const item: Item = { ...of, placed, resized: true };
  return offSlide(w, [item]) ?? (grown === null ? outsideGroup(w, [item]) : null);
}

interface Walked {
  readonly piece: PieceModel;
  readonly path: readonly number[];
}

function walk(pieces: readonly PieceModel[], path: readonly number[] = []): Walked[] {
  return pieces.flatMap((p, i) => [
    { piece: p, path: [...path, i] },
    ...walk(p.children, [...path, i]),
  ]);
}

type Motion = { dx: number; dy: number; resized: boolean };

/** Each shape id the op moves, with its offset and whether it is resized; a group's members move with it. */
function motions(items: readonly Item[]): Map<number, Motion> {
  const out = new Map<number, Motion>();
  for (const i of items) {
    const b = forward(i.placed);
    const m = {
      dx: b.x - i.box0.x,
      dy: b.y - i.box0.y,
      resized: i.resized || b.w !== i.box0.w || b.h !== i.box0.h,
    };
    if (m.dx === 0 && m.dy === 0 && !m.resized) continue;
    for (const x of walk([i.u.piece])) out.set(x.piece.fileId, m);
  }
  return out;
}

/**
 * The joined piece that breaks a connector's join, chosen so that the call with it and the connectors that join it
 * added applies: a piece the op leaves behind, an end before the connector itself. No added target mends a resize
 * or pieces moved by different offsets, so a resized piece comes first and an offset that differs last.
 */
function breaker(
  joined: readonly number[],
  moves: ReadonlyMap<number, Motion>,
  connector: number,
): number | undefined {
  const first = joined.map((id) => moves.get(id)).find((m) => m !== undefined);
  if (first === undefined) return undefined;
  const left = joined.filter((id) => !moves.has(id));
  return (
    joined.find((id) => moves.get(id)?.resized === true) ??
    left.find((id) => id !== connector) ??
    left[0] ??
    joined.find((id) => {
      const m = moves.get(id);
      return m !== undefined && (m.dx !== first.dx || m.dy !== first.dy);
    })
  );
}

function connected(w: LookWork, slide: SlideModel, items: readonly Item[]): RefusalReason | null {
  const moves = motions(items.filter((i) => i.u.slide === slide));
  if (moves.size === 0) return null;
  const all = walk(slide.pieces);
  const byId = new Map(all.map((x) => [x.piece.fileId, x] as const));
  for (const c of all) {
    const ends = c.piece.connector;
    if (ends === null) continue;
    const joined = [c.piece.fileId, ends.start, ends.end].flatMap((id) =>
      id === null || !byId.has(id) ? [] : [id],
    );
    // A line joined to no piece of the slide has no join to break: it moves and sizes as any piece.
    if (joined.length === 1) continue;
    const id = breaker(joined, moves, c.piece.fileId);
    const offender = id === undefined ? undefined : byId.get(id);
    if (offender === undefined) continue;
    const anchor = anchorAt(w, slide, offender.path);
    const connectors = all.flatMap((x) =>
      x.piece.connector !== null &&
      (x.piece.connector.start === id || x.piece.connector.end === id || x.piece.fileId === id)
        ? [anchorAt(w, slide, x.path)]
        : [],
    );
    if (anchor !== null)
      return {
        code: "connected_piece",
        anchor,
        connectors: connectors.filter((a): a is AnchorId => a !== null),
      };
  }
  return null;
}

export function placeGuards(
  w: LookWork,
  items: readonly Item[],
  moved: readonly Item[],
): RefusalReason | null {
  const slides = [...new Set(moved.map((i) => i.u.slide))];
  return (
    offSlide(w, moved) ??
    outsideGroup(w, moved) ??
    slides.reduce<RefusalReason | null>((r, s) => r ?? connected(w, s, items), null)
  );
}
