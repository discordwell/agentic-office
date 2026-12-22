// Where a new comment's markers go in its paragraph: w:commentRangeStart before the first character of the span,
// w:commentRangeEnd after its last, and the w:commentReference run right after the end. A boundary inside a run of
// text splits the run; one at an atom or at the edge of a pending change goes beside that markup. A boundary inside a
// pending insertion, anyone's, splits it in two at the edge, each half keeping its author and date, the second under
// a new id, with the marker between them, as Word writes it; one inside a run an atom shares
// splits that run. A boundary inside a pending move is refused, never forced.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import type { Layout, Segment } from "../ops/layout.ts";
import type { RunWork } from "../revisions/write/runs.ts";
import type { Revision } from "../wml/index.ts";
import { elementRange, tagName, type XmlTokens } from "../xml/index.ts";

type Shown = Exclude<Segment, { k: "gone" }>;

/** The end tags that close the elements from a marker's place up to a revision it splits, and those elements,
 * innermost first, which reopen after it. */
export interface Around {
  readonly close: string;
  readonly chain: readonly number[];
}

/** A marker at a source offset of the part, or inside a run at a match offset. `xml` names it until it is written:
 * "start" for the range start, "end" for the range end with the reference run. */
export type Marker =
  | {
      readonly k: "offset";
      readonly offset: number;
      readonly xml: string;
      readonly around?: Around;
    }
  | {
      readonly k: "run";
      readonly run: number;
      readonly insert: RunWork["inserts"][number];
      readonly around?: Around;
    };

export interface PlaceInput {
  readonly t: XmlTokens;
  readonly layout: Layout;
  readonly anchor: AnchorId;
  readonly index: number;
  readonly own: (r: Revision) => boolean;
  /** The moves no marker goes inside (ops/targets.ts closedMove). */
  readonly closed: (r: Revision) => boolean;
}

const revsOf = (s: Shown): readonly Revision[] => (s.k === "atom" ? s.revs : s.leaf.revs);
const shown = (s: Segment): s is Shown => s.k !== "gone";

function spanText(p: PlaceInput, rev: Revision): { from: number; to: number } {
  const inside = p.layout.segments.filter(
    (s) => shown(s) && revsOf(s).some((r) => r.at === rev.at),
  );
  return { from: inside[0]?.from ?? 0, to: inside.at(-1)?.to ?? 0 };
}

/** The tags around element `el` up to and including `outer`: closed before the marker, reopened after it. */
function aroundOf(t: XmlTokens, el: number, outer: number): Around {
  const chain: number[] = [];
  for (let a = t.parent[el] ?? -1; a !== -1; a = t.parent[a] ?? -1) {
    chain.push(a);
    if (a === outer) break;
  }
  return { close: chain.map((a) => `</${tagName(t, a)}>`).join(""), chain };
}

/** The text runs of an atom's first or last run that share it with the atom. */
const sharer = (p: PlaceInput, run: number, at: number, side: "ends" | "starts"): boolean =>
  p.layout.segments.some(
    (x) =>
      (x.k === "text" || x.k === "char") &&
      x.leaf.run === run &&
      (side === "ends" ? x.to === at : x.from === at),
  );

/** A marker before match offset `from` (start) or after match offset `to` (end), at segment s. */
function markerAt(p: PlaceInput, s: Shown, at: number, xml: string, start: boolean): Marker {
  const t = p.t;
  if (s.k !== "atom")
    return { k: "run", run: s.leaf.run, insert: { at, side: start ? "before" : "after", xml } };
  const run = start ? s.first : s.last;
  // An atom that shares its run with text: the marker goes between them, splitting the run.
  if (start && sharer(p, run, at, "ends"))
    return { k: "run", run, insert: { at, side: "after", xml } };
  if (!start && sharer(p, run, at, "starts"))
    return { k: "run", run, insert: { at, side: "before", xml } };
  return start
    ? { k: "offset", offset: t.start[s.first] ?? 0, xml }
    : { k: "offset", offset: elementRange(t, s.last).to, xml };
}

/** The marker at a boundary inside pending revision `outer`: the revision split there, or a move refused. */
function inside(
  p: PlaceInput,
  s: Shown,
  outer: Revision,
  at: number,
  xml: string,
  start: boolean,
): Marker | RefusalReason {
  if (p.closed(outer))
    return { code: "unsafe_revision_shape", anchor: p.anchor, shape: "span_crosses_move" };
  const m = markerAt(p, s, at, xml, start);
  const el = m.k === "run" ? m.run : s.k === "atom" ? (start ? s.first : s.last) : s.leaf.run;
  return { ...m, around: aroundOf(p.t, el, outer.at) };
}

/** The start marker before match offset `from`. */
export function startMarker(p: PlaceInput, from: number, xml: string): Marker | RefusalReason {
  const s = p.layout.segments.find((x): x is Shown => shown(x) && x.to > from);
  if (s === undefined)
    return { code: "core_fault", guard: "post_write_check", id: "comment start" };
  const outer = revsOf(s)[0];
  if (outer === undefined) return markerAt(p, s, from, xml, true);
  if (spanText(p, outer).from === from)
    return { k: "offset", offset: p.t.start[outer.at] ?? 0, xml };
  return inside(p, s, outer, from, xml, true);
}

/** The end marker and the reference run after match offset `to`. */
export function endMarker(p: PlaceInput, to: number, xml: string): Marker | RefusalReason {
  const s = p.layout.segments.filter((x): x is Shown => shown(x) && x.from < to).at(-1);
  if (s === undefined) return { code: "core_fault", guard: "post_write_check", id: "comment end" };
  const outer = revsOf(s)[0];
  if (outer === undefined) return markerAt(p, s, to, xml, false);
  if (spanText(p, outer).to === to)
    return { k: "offset", offset: elementRange(p.t, outer.at).to, xml };
  return inside(p, s, outer, to, xml, false);
}
