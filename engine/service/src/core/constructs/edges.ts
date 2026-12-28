// Where a wrapper's start and end tags go around words: before the first shown character and after the last. A
// boundary inside a run of text splits the run; one at an atom, or at the edge of the turn's own pending change, goes
// beside that markup. Both tags must have one parent, or the markup would not nest: words that cross the edge of a
// link, a control, a field or a pending change are refused, never forced.
import type { RefusalReason } from "@agentic-office/contracts";
import type { Segment } from "../ops/layout.ts";
import { pendingChange } from "../ops/targets.ts";
import type { Piece, Revision } from "../wml/index.ts";
import { elementRange } from "../xml/index.ts";
import { issue, type Words } from "./words.ts";

type Shown = Exclude<Segment, { k: "gone" }>;
const isShown = (s: Segment): s is Shown => s.k !== "gone";
const revsOf = (s: Shown): readonly Revision[] => (s.k === "atom" ? s.revs : s.leaf.revs);

/** A tag placed in a run at a match offset, or at a source offset of the part. `parent`: the element it goes in. */
export type Edge =
  | {
      readonly k: "run";
      readonly run: number;
      readonly at: number;
      readonly side: "before" | "after";
      readonly parent: number;
    }
  | { readonly k: "offset"; readonly offset: number; readonly parent: number };

export interface EdgeInput {
  readonly words: Words;
  readonly own: (r: Revision) => boolean;
  /** "ops[i]", for the refusals' paths. */
  readonly path: string;
  /** The tags are a bookmark's, which may stand in a pending change as beside it. */
  readonly mark?: true;
  /** What goes in closes an insertion of another's that it stands in, and opens it again (write-notes.ts). */
  readonly parts?: true;
}

/** The match range a revision's shown text covers in the paragraph. */
function revisionRange(w: Words, rev: Revision): { from: number; to: number } {
  const inside = w.layout.segments.filter(
    (s) => isShown(s) && revsOf(s).some((r) => r.at === rev.at),
  );
  return { from: inside[0]?.from ?? 0, to: inside.at(-1)?.to ?? 0 };
}

function revisionProblem(e: EdgeInput, rev: Revision): RefusalReason | null {
  if (rev.kind === "moveFrom" || rev.kind === "moveTo")
    return {
      code: "unsafe_revision_shape",
      anchor: e.words.target.anchor,
      shape: "span_crosses_move",
    };
  if (e.own(rev) || (e.parts === true && rev.kind === "ins")) return null;
  const { from, to } = revisionRange(e.words, rev);
  return {
    code: "overlaps_foreign_revision",
    anchor: e.words.target.anchor,
    revision: pendingChange(rev, e.words.layout.text.slice(from, to)),
  };
}

/** An atom whose run also holds text cannot have a tag placed beside it without moving that text. */
function sharesRun(e: EdgeInput, s: Shown, run: number): RefusalReason | null {
  if (s.k !== "atom") return null;
  const shared = e.words.layout.segments.some(
    (x) => (x.k === "text" || x.k === "char") && x.leaf.run === run,
  );
  return shared
    ? issue(
        `${e.path}.expect`,
        `the words start or end at ${s.token}, which shares one run with text`,
        "words that start and end in plain text beside it",
      )
    : null;
}

/** At a pending change: refused unless the turn's own; at the own change's edge, a tag just outside it. */
function revisionEdge(
  e: EdgeInput,
  s: Shown,
  pos: number,
  side: "open" | "close",
): Edge | RefusalReason | null {
  for (const rev of revsOf(s)) {
    const problem = revisionProblem(e, rev);
    if (problem !== null) return problem;
  }
  const outer = revsOf(s)[0];
  if (outer === undefined) return null;
  const t = e.words.n.t;
  const range = revisionRange(e.words, outer);
  if ((side === "open" ? range.from : range.to) !== pos) return null;
  const parent = t.parent[outer.at] ?? -1;
  return side === "open"
    ? { k: "offset", offset: t.start[outer.at] ?? 0, parent }
    : { k: "offset", offset: elementRange(t, outer.at).to, parent };
}

/** The tag before match offset `pos` (side "open") or after it (side "close"); `within`: in the change that starts or ends there. */
export function edgeAt(e: EdgeInput, pos: number, side: "open" | "close", within = false): Edge | RefusalReason {
  const w = e.words;
  const t = w.n.t;
  const shown = w.layout.segments.filter(isShown);
  const s =
    side === "open" ? shown.find((x) => x.to > pos) : shown.filter((x) => x.from < pos).at(-1);
  if (s === undefined) return { code: "core_fault", guard: "post_write_check", id: `edge ${side}` };
  const outside = revisionEdge(e, s, pos, side);
  if (outside !== null && !(within && "k" in outside)) return outside;
  if (s.k === "atom") {
    const el = side === "open" ? s.first : s.last;
    const shared = sharesRun(e, s, el);
    if (shared !== null) return shared;
    return side === "open"
      ? { k: "offset", offset: t.start[el] ?? 0, parent: t.parent[el] ?? -1 }
      : { k: "offset", offset: elementRange(t, el).to, parent: t.parent[el] ?? -1 };
  }
  return {
    k: "run",
    run: s.leaf.run,
    at: pos,
    side: side === "open" ? "before" : "after",
    parent: t.parent[s.leaf.run] ?? -1,
  };
}

/** Both edges of the words, with one parent, or the refusal. */
export function edgesOf(e: EdgeInput, within = false): { open: Edge; close: Edge } | RefusalReason {
  const open = edgeAt(e, e.words.span.from, "open", within);
  if (!("k" in open)) return open;
  const close = edgeAt(e, e.words.span.to, "close", within);
  if (!("k" in close)) return close;
  // The first words of a new line whose rest is not named: both tags go in the change that holds the line.
  if (open.parent !== close.parent && e.mark === true && !within) return edgesOf(e, true);
  if (open.parent !== close.parent)
    return issue(
      `${e.path}.expect`,
      "the words cross the edge of a link, a content control, a field or a pending change",
      "words wholly inside it, or words around it whole",
    );
  return { open, close };
}

export type Wrapper = Extract<Piece, { k: "link" | "control" }>;

/** The match range a link's or control's text covers, by the segments its markup holds. */
export function rangeOf(w: Words, p: Wrapper): { from: number; to: number } | null {
  const el = p.at;
  const last = p.k === "link" && p.field !== undefined ? p.field.end : el;
  const end = w.n.t.pair[last] ?? last;
  const inside = w.layout.segments.filter((s) => {
    if (!isShown(s)) return false;
    const at = s.k === "atom" ? s.first : s.leaf.el;
    return at >= el && at <= end;
  });
  if (inside.length === 0) return null;
  return { from: inside[0]?.from ?? 0, to: inside.at(-1)?.to ?? 0 };
}

/** Every link and inline control of the paragraph, outermost first. */
export function wrappersIn(pieces: readonly Piece[]): Wrapper[] {
  const out: Wrapper[] = [];
  for (const p of pieces) {
    if (p.k === "link" || p.k === "control") {
      out.push(p);
      out.push(...wrappersIn(p.children));
    } else if (p.k === "field") out.push(...wrappersIn(p.result));
  }
  return out;
}

/** The link or control whose text is exactly the words, or null. */
export function wrapperOf(w: Words, kind: "link" | "control"): Wrapper | null {
  return (
    wrappersIn(w.para.pieces).find((p) => {
      if (p.k !== kind) return false;
      const r = rangeOf(w, p);
      return r !== null && r.from === w.span.from && r.to === w.span.to;
    }) ?? null
  );
}
