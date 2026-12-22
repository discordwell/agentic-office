// New text at a link's edge, and a link whose every word an edit takes. Text typed beside a link stands beside it, as
// Word leaves it when a person types there; and a HYPERLINK field left with no words goes with its codes, which would
// stay behind unseen, as an emptied w:hyperlink goes when the change is accepted.
import type { TurnStamp } from "@agentic-office/types";
import type { CharSeg, Layout, Segment, TextSeg } from "../../ops/layout.ts";
import { child, children, type Named, type Piece, type WPara } from "../../wml/index.ts";
import { elementRange, type XmlSplice } from "../../xml/index.ts";
import type { RevisionIds } from "./ids.ts";
import { deletedSimpleField, type RunWork } from "./runs.ts";
import { wAt } from "./xml.ts";

type LinkPiece = Extract<Piece, { k: "link" }>;
type Shown = TextSeg | CharSeg;

/** What of a paragraph's edit this reads. */
export interface LinkedParagraph {
  readonly n: Named;
  readonly para: WPara;
  readonly layout: Layout;
}

function linksIn(pieces: readonly Piece[]): LinkPiece[] {
  return pieces.flatMap((p) =>
    p.k === "link" ? [p] : p.k === "control" ? linksIn(p.children) : [],
  );
}

const lastOf = (n: Named, l: LinkPiece): number => {
  const el = l.field?.end ?? l.at;
  return n.t.pair[el] ?? el;
};

/** The link that holds run `run`, or undefined. */
function linkAround(e: LinkedParagraph, run: number | undefined): LinkPiece | undefined {
  if (run === undefined) return undefined;
  return linksIn(e.para.pieces).find((l) => l.at <= run && run <= lastOf(e.n, l));
}

/**
 * Where text typed at offset p goes when a link starts or ends there, given the texts beside it: in the run of the one
 * that is in no link, or between the link and what stands beside it; null when p is no link's edge, as beside an
 * object in it.
 */
export function besideLink(
  e: LinkedParagraph,
  p: number,
  left: Shown | undefined,
  right: Shown | undefined,
): { readonly in: "left" | "right" } | { readonly offset: number } | null {
  const atom = (at: "from" | "to"): number | undefined =>
    e.layout.segments.flatMap((s) => (s.k === "atom" && s[at] === p ? [s.first] : []))[0];
  const before = linkAround(e, left?.leaf.run ?? atom("to"));
  const after = linkAround(e, right?.leaf.run ?? atom("from"));
  if (before === after) return null;
  if (left !== undefined && before === undefined) return { in: "left" };
  if (right !== undefined && after === undefined) return { in: "right" };
  if (before !== undefined)
    return { offset: elementRange(e.n.t, before.field?.end ?? before.at).to };
  return after === undefined ? null : { offset: e.n.t.start[after.at] ?? 0 };
}

/** The paragraph's texts that stand in no link. */
export const plainTexts = (e: LinkedParagraph): TextSeg[] =>
  e.layout.segments.filter(
    (s): s is TextSeg => s.k === "text" && linkAround(e, s.leaf.run) === undefined,
  );

/**
 * Deletes the codes of each HYPERLINK field whose every word the edit takes and that gets no new one: a complex
 * field's runs with its words, a simple field whole in place of them.
 */
export function dropEmptiedFields(
  e: LinkedParagraph,
  regions: readonly { readonly from: number; readonly to: number }[],
  works: Map<number, RunWork>,
  offsets: XmlSplice[],
  workFor: (run: number) => RunWork,
  ids: RevisionIds,
  stamp: TurnStamp,
): void {
  const n = e.n;
  for (const l of linksIn(e.para.pieces)) {
    if (l.field === undefined) continue;
    const [first, last] = [l.at, lastOf(n, l)];
    const words = e.layout.segments.filter(
      (s: Segment): s is Shown =>
        (s.k === "text" || s.k === "char") && s.leaf.run >= first && s.leaf.run <= last,
    );
    const taken = (s: Shown): boolean => regions.some((r) => r.from <= s.from && s.to <= r.to);
    const mine = [...works].filter(([run]) => run >= first && run <= last);
    if (words.length === 0 || !words.every(taken) || mine.some(([, w]) => w.inserts.length > 0))
      continue;
    if (n.name[l.at] === "w:fldSimple") {
      for (const [run] of mine) works.delete(run);
      const text = deletedSimpleField(n, wAt(n.t, l.at), l.at, ids, stamp);
      offsets.push({ ...elementRange(n.t, l.at), text });
      continue;
    }
    const codes = [l.at, l.field.end];
    for (const c of children(n, n.t.parent[l.at] ?? -1))
      if (c > l.at && c <= l.field.last) codes.push(c);
    for (const run of codes)
      for (const c of children(n, run))
        if (c !== child(n, run, "w:rPr")) workFor(run).atoms?.add(c);
  }
}
