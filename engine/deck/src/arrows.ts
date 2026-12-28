// A connector as its line names it: `arrow from {a} right to {b} left`, the pieces it is glued to in the way its
// arrowhead points and the side of each it leaves or meets, or `line` with no head and `double arrow` with two; an end
// glued to nothing is left out, and one glued to nothing at all is an `arrow` or a `line` in its box (arrow-points.ts). An elbow or a curve is a fact, and so
// is a dashed or a dotted line, and a piece it runs through; its width and colour are its outline's (ao/deck
// outline.ts). The words beside one say so, `beside {anchor}`.
import { arrowOf } from "@agentic-office/service/ao/deck";
import {
  crossings,
  joinedOn,
  kindOf,
  sideOf,
  stoodOf,
  wordsBeside,
  type Crossing,
  type Joined,
  type Tie,
} from "@agentic-office/service/core/connect";
import type { PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import { wayShown } from "./arrow-points.ts";

/** Whether a piece's label is a connector's, an older folder's `connector` too. */
export const isConnector = (label: string): boolean => arrowOf(label) !== null;

/** The anchors of the pieces a connector's label says it joins. */
export const joinedBy = (label: string): string[] => {
  const a = arrowOf(label);
  return [a?.from, a?.to].flatMap((e) => (e?.anchor == null ? [] : [e.anchor]));
};

/** What a connector's line, or that of the words beside one, shows of it. */
export interface ArrowShown {
  /** The connector's name; null for words beside one, which keep their own. */
  readonly label: string | null;
  readonly facts: readonly string[];
}

const dashOf = (dash: string | null | undefined): string[] =>
  dash == null || dash === "solid" ? [] : [/^(?:sys)?dot$/iu.test(dash) ? "dotted" : "dashed"];

/** Whether a connector's start is where its arrowhead points, so that its line names its end first. */
const isBack = ({ c }: Joined): boolean => c.piece.connector?.heads.start === true && !c.piece.connector.heads.end;

const ROUND = { straight: "a straight line", elbow: "an elbow", curved: "a curve" } as const;

/** A piece a connector runs through, with the way round it, as facts with no ": " and no " · " in them. */
function throughFact(line: Joined, x: Crossing, anchorOf: (p: PieceModel) => string | null): string[] {
  const at = anchorOf(x.over.piece);
  if (at === null || line.start === null || line.end === null) return [];
  const said = (tie: Tie, site: number): string => {
    const side = sideOf(tie.on, site);
    return `{${anchorOf(tie.on.piece) ?? ""}}${side === null ? "" : ` ${side}`}`;
  };
  if (x.round === null) return [`runs through {${at}}`];
  const ends = [said(line.start, x.round.start.idx), said(line.end, x.round.end.idx)];
  const [from, to] = isBack(line) ? ends.toReversed() : ends;
  return [`runs through {${at}}, which ${ROUND[x.round.kind]} from ${from} to ${to} goes round`];
}

/** Each connector of a slide as its line names it, and the words beside one with it; `anchorOf` a piece's anchor. */
export function arrowsShown(
  slide: SlideModel,
  anchorOf: (p: PieceModel) => string | null,
): Map<PieceModel, ArrowShown> {
  const out = new Map<PieceModel, ArrowShown>();
  const all = stoodOf(slide.pieces);
  const lines = joinedOn(all);
  if (lines.length === 0) return out;
  const words = wordsBeside(all, lines);
  const over = crossings(all, lines, words);
  const said = (word: string, tie: Tie | null): string => {
    const anchor = tie === null ? null : anchorOf(tie.on.piece);
    const side = tie === null || anchor === null ? null : sideOf(tie.on, tie.glue.idx);
    return anchor === null ? "" : ` ${word} {${anchor}}${side === null ? "" : ` ${side}`}`;
  };
  for (const line of lines) {
    const { piece } = line.c;
    const heads = piece.connector?.heads ?? { start: false, end: false };
    const back = isBack(line);
    const ends = `${said("from", back ? line.end : line.start)}${said("to", back ? line.start : line.end)}`;
    const word = heads.start && heads.end ? "double arrow" : heads.start || heads.end ? "arrow" : "line";
    const kind = kindOf(piece.geometry);
    const points = back ? line.path.toReversed() : line.path;
    const [first, end] = [points[0], points.at(-1)];
    const facts = [
      ...(ends !== "" || first === undefined || end === undefined ? [] : wayShown(first, end, word === "arrow")),
      ...(kind === "straight" ? [] : [kind]),
      ...dashOf(piece.connector?.dash),
      ...(over.get(line) ?? []).flatMap((x) => throughFact(line, x, anchorOf)),
    ];
    out.set(piece, { label: `${word}${ends}`, facts });
  }
  for (const [s, line] of words) {
    const at = anchorOf(line.c.piece);
    if (at !== null && (line.start !== null || line.end !== null)) out.set(s.piece, { label: null, facts: [`beside {${at}}`] });
  }
  return out;
}
