// A connector as its line names it: `arrow from {a} right to {b} left`, the pieces it is glued to in the way its
// arrowhead points and the side of each it leaves or meets, or `line` with no head and `double arrow` with two; an end
// glued to nothing is left out, and one glued to nothing at all is a `connector`. An elbow or a curve is a fact.
import { joinedOn, kindOf, sideOf, stoodOf, type Side, type Tie } from "@agentic-office/service/core/connect";
import type { PieceModel, SlideModel } from "@agentic-office/service/core/pml";

const SIDE = "(?:top|bottom)(?: (?:left|right))?|left|right";
const END = `\\{([a-z0-9]+)\\}(?: (${SIDE}))?`;
const NAMED = new RegExp(`^(arrow|double arrow|line)(?= (?:from|to) )(?: from ${END})?(?: to ${END})?$`, "u");

/** An end as a line writes it: the piece's anchor and the side, where it gives one. */
export interface ArrowEnd {
  readonly anchor: string;
  readonly side: Side | null;
}

export interface ArrowName {
  readonly kind: "arrow" | "double arrow" | "line";
  readonly from: ArrowEnd | null;
  readonly to: ArrowEnd | null;
}

const endOf = (anchor: string | undefined, side: string | undefined): ArrowEnd | null =>
  anchor === undefined ? null : { anchor, side: (side ?? null) as Side | null };

/** What a label that names a connector by its ends says; null for any other. */
export function arrowOf(label: string): ArrowName | null {
  const m = NAMED.exec(label);
  if (m === null) return null;
  return { kind: m[1] as ArrowName["kind"], from: endOf(m[2], m[3]), to: endOf(m[4], m[5]) };
}

/** Whether a piece's label is a connector's. */
export const isConnector = (label: string): boolean => label === "connector" || arrowOf(label) !== null;

/** The anchors of the pieces a connector's label says it joins. */
export const joinedBy = (label: string): string[] => {
  const a = arrowOf(label);
  return [a?.from, a?.to].flatMap((e) => (e == null ? [] : [e.anchor]));
};

/** How a connector is named and drawn. */
export interface ArrowShown {
  readonly label: string;
  readonly facts: readonly string[];
}

/** Each connector of a slide as its line names it, `anchorOf` a piece's anchor. */
export function arrowsShown(
  slide: SlideModel,
  anchorOf: (p: PieceModel) => string | null,
): Map<PieceModel, ArrowShown> {
  const out = new Map<PieceModel, ArrowShown>();
  for (const { c, start, end } of joinedOn(stoodOf(slide.pieces))) {
    const { piece } = c;
    const heads = piece.connector?.heads ?? { start: false, end: false };
    const back = heads.start && !heads.end;
    const said = (word: string, tie: Tie | null): string => {
      const anchor = tie === null ? null : anchorOf(tie.on.piece);
      const side = tie === null ? null : sideOf(tie.on, tie.glue.idx);
      return anchor === null ? "" : ` ${word} {${anchor}}${side === null ? "" : ` ${side}`}`;
    };
    const ends = `${said("from", back ? end : start)}${said("to", back ? start : end)}`;
    const word = heads.start && heads.end ? "double arrow" : heads.start || heads.end ? "arrow" : "line";
    const kind = kindOf(piece.geometry);
    out.set(piece, { label: ends === "" ? "connector" : `${word}${ends}`, facts: kind === "straight" ? [] : [kind] });
  }
  return out;
}
