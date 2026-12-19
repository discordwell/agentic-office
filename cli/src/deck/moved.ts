// The anchors a slide's file puts under another piece than the base's file did: a paragraph moved to another box, a
// row to another table, a member out of its group or into one, and each line under one of those. A line of one that a
// save does not write goes back where the agent wrote it, not in place of the file's line (lines.ts placeKept).
import { parseSlide, type Known, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";

/** Each anchor's piece: a paragraph's or a cell's piece, a member's group, null at the slide's top level. */
function ownersOf(doc: SlideDoc): Map<string, string | null> {
  const out = new Map<string, string | null>();
  const visit = (ps: readonly PieceNode[], group: string | null): void => {
    for (const p of ps) {
      if (p.anchor !== null) out.set(p.anchor, group);
      for (const x of p.paras) if (x.anchor !== null) out.set(x.anchor, p.anchor);
      for (const r of p.rows) for (const c of r.cells) if (c.anchor !== null) out.set(c.anchor, p.anchor);
      visit(p.members, p.anchor);
    }
  };
  visit(doc.pieces, null);
  for (const x of doc.notes?.paras ?? []) if (x.anchor !== null) out.set(x.anchor, doc.notes?.anchor ?? null);
  return out;
}

/** The anchors `mine` puts under another piece than `base` did, or under a piece that moved so. */
export function movedAnchors(mine: string, base: string, known: Known): ReadonlySet<string> {
  const [is, was] = [ownersOf(parseSlide(mine, known)), ownersOf(parseSlide(base, known))];
  const moved = (a: string, depth: number): boolean => {
    const [to, from] = [is.get(a), was.get(a)];
    if (to === undefined || from === undefined) return false;
    return to !== from || (to !== null && depth < 8 && moved(to, depth + 1));
  };
  return new Set([...is.keys()].filter((a) => moved(a, 0)));
}
