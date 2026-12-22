// What a place op must leave true: no piece wholly off the slide. The connectors glued to what it moves follow, and a
// group grows round a member moved out of it, once the batch is planned (lead.ts, grow.ts); a copy and a row's new piece
// stay inside their group's box.
import type { RefusalReason } from "@agentic-office/contracts";
import type { Box, Emu } from "@agentic-office/types";
import { inches } from "@agentic-office/types";
import { pieceAt, type Xfrm } from "../../pml/index.ts";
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

/** A row's guards (place-row.ts): on the slide, and inside its group. */
export const placeGuards = (w: LookWork, moved: readonly Item[]): RefusalReason | null =>
  offSlide(w, moved) ?? outsideGroup(w, moved);
