// What a region of a replacement may not touch. doc.edit refuses only a pending move and an atom token written as new
// text: another author's pending change is no reason to refuse, since the writer nests our deletion in their
// insertion and puts our insertion between its halves, and their deletion, which the line does not show, stays
// theirs; a whole atom a region covers is deleted, and a cut through one is refused earlier (replace.ts). The
// compare's redline refuses another author's change and every atom (regionProblem), as a gap of its own.
import type { RefusalReason } from "@agentic-office/contracts";
import type { TurnStamp } from "@agentic-office/types";
import type { Revision } from "../wml/index.ts";
import { isAtom, tokenize, type Region } from "./diff.ts";
import type { Layout, Segment } from "./layout.ts";
import { ownBy, pendingChange, type Target } from "./targets.ts";

const MOVES = new Set<Revision["kind"]>(["moveFrom", "moveTo"]);

const revsOf = (s: Segment): readonly Revision[] =>
  s.k === "text" || s.k === "char" ? s.leaf.revs : s.revs;

/** True when the region deletes the segment, inserts inside it, or deletes on both sides of a pending removal. */
function touched(s: Segment, r: Region): boolean {
  if (s.k === "gone") return s.from > r.from && s.from < r.to;
  if (r.from === r.to) return r.from > s.from && r.from < s.to;
  return s.from < r.to && s.to > r.from;
}

/**
 * doc.edit's refusal for the first region that touches what it may not, or null; `copied`: fields it copies. No region
 * goes in a move that is `closed` (targets.ts closedMove), and none strikes words of any: a w:del inside a w:moveTo is
 * lost on LibreOffice, whose Accept keeps the struck words.
 */
export function editProblem(
  t: Target,
  layout: Layout,
  regions: readonly Region[],
  copied: ReadonlySet<string>,
  closed: (r: Revision) => boolean,
): RefusalReason | null {
  for (const r of regions) {
    // The word diff keeps every atom it can pair; one left in new text would be written as plain words.
    const written = tokenize(r.text).find((x) => isAtom(x.text) && !copied.has(x.text));
    if (written !== undefined)
      return { code: "would_drop_atom", anchor: t.anchor, atoms: [written.text], how: "reordered" };
    for (const s of layout.segments)
      if (touched(s, r) && revsOf(s).some((x) => closed(x) || (r.to > r.from && MOVES.has(x.kind))))
        return { code: "unsafe_revision_shape", anchor: t.anchor, shape: "span_crosses_move" };
  }
  return null;
}

/** A pending deletion or move inside the region, between characters it deletes. */
function goneProblem(
  s: Segment,
  r: Region,
  own: (x: Revision) => boolean,
  t: Target,
): RefusalReason | null {
  if (s.k !== "gone" || !touched(s, r)) return null;
  if (s.revs.some((x) => MOVES.has(x.kind)))
    return { code: "unsafe_revision_shape", anchor: t.anchor, shape: "span_crosses_move" };
  if (s.revs.some((x) => !own(x)))
    return {
      code: "unsafe_revision_shape",
      anchor: t.anchor,
      shape: "span_crosses_foreign_deletion",
    };
  return null;
}

/** Shown text the region deletes, or splits to insert into, that another author's pending change holds. */
function shownProblem(
  s: Segment,
  r: Region,
  own: (x: Revision) => boolean,
  t: Target,
  layout: Layout,
): RefusalReason | null {
  if ((s.k !== "text" && s.k !== "char") || !touched(s, r)) return null;
  const leaf = s.leaf;
  if (leaf.revs.some((x) => MOVES.has(x.kind)))
    return { code: "unsafe_revision_shape", anchor: t.anchor, shape: "span_crosses_move" };
  const format = leaf.format !== null && !own(leaf.format) ? leaf.format : null;
  const theirs = leaf.revs.find((x) => !own(x)) ?? format;
  if (theirs === null || theirs === undefined) return null;
  return {
    code: "overlaps_foreign_revision",
    anchor: t.anchor,
    revision: pendingChange(theirs, layout.text.slice(s.from, s.to)),
  };
}

/** The compare's refusal for the first region that touches an atom or another author's pending change, or null. */
export function regionProblem(
  t: Target,
  layout: Layout,
  regions: readonly Region[],
  stamp: TurnStamp,
): RefusalReason | null {
  const own = ownBy(stamp);
  for (const r of regions)
    for (const s of layout.segments) {
      if (s.k === "atom" && s.from < r.to && s.to > r.from)
        return { code: "would_drop_atom", anchor: t.anchor, atoms: [s.token], how: "missing" };
      const problem = goneProblem(s, r, own, t) ?? shownProblem(s, r, own, t, layout);
      if (problem !== null) return problem;
    }
  return null;
}
