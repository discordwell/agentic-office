// A unit's line as the effect guard compares it: what the projection prints of it, with every mark the unit shows
// rather than those the class leaves unprinted, so a class that a batch's votes moved does not read as an untouched
// unit that changed. A piece's or cell's text counts only while it holds one paragraph, which its anchor then stands
// for.
import { markedText } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import type { BoundDeck } from "../anchors/deck-bind.ts";
import { chartKey } from "../pieces/chart.ts";
import { bulletKey } from "../pieces/looks.ts";
import { paragraphTokens, plainText } from "../pieces/text.ts";
import {
  effectivePara,
  onceForSlide,
  pieceAt,
  type ParagraphModel,
  type PieceModel,
  type TextBody,
} from "../pml/index.ts";
import { unitIn, type BodyLoc, type Unit } from "./units.ts";
import type { DeckState } from "../pieces/state.ts";

export function paragraphLine(state: DeckState, loc: BodyLoc, p: number): string {
  const para = loc.body.paragraphs[p];
  if (para === undefined) return "";
  return onceForSlide(state.deck, loc.slide, `line ${JSON.stringify([loc.at, p])}`, () => {
    const tokens = paragraphTokens(state.doc, state.deck, loc.slide, loc.at, p, para);
    const bullet = bulletKey(effectivePara(state.deck, loc.slide, loc.at, p).bullet);
    return `L${para.level}|${bullet}|${markedText(tokens, [])}`;
  });
}

/** The plain text a unit holds: its paragraph, or the one paragraph its piece or cell stands for. */
export function unitText(u: Unit): string | null {
  if (u.kind === "paragraph") {
    const para = u.body.body.paragraphs[u.paragraph];
    return para === undefined ? null : plainText(para);
  }
  const body: TextBody | null =
    u.kind === "piece" || u.kind === "member" || u.kind === "cell" ? (u.body?.body ?? null) : null;
  const only: ParagraphModel | undefined =
    body?.paragraphs.length === 1 ? body.paragraphs[0] : undefined;
  return only === undefined ? null : plainText(only);
}

export const paragraphCount = (u: Unit): number =>
  u.kind === "piece" || u.kind === "member" || u.kind === "cell"
    ? (u.body?.body.paragraphs.length ?? 0)
    : 0;

/** A chart's words and points, so the guard holds them; "" for any other piece. */
function chartPart(state: DeckState, p: PieceModel): string {
  const chart = p.kind === "chart" ? chartKey(state.doc, p) : null;
  return chart === null ? "" : `|chart ${chart}`;
}

/** The unit's line; `withText` adds the one paragraph a piece or cell stands for. */
export function unitLine(state: DeckState, u: Unit, withText: boolean): string | null {
  switch (u.kind) {
    case "slide":
      return `slide|${u.slide.hidden}|${u.slide.layout}`;
    case "notes":
    case "bullet_group":
      return null;
    case "paragraph":
      return paragraphLine(state, u.body, u.paragraph);
    case "cell":
      return withText && u.body.body.paragraphs.length === 1
        ? `cell|${paragraphLine(state, u.body, 0)}`
        : "cell";
    case "piece":
    case "member": {
      const p = pieceAt(u.slide.pieces, u.path) ?? u.piece;
      const b = p.box;
      const head = `${p.kind}|${p.name}|${p.alt ?? ""}|${b.x},${b.y},${b.w},${b.h}|${p.placeholder?.type ?? ""}:${p.placeholder?.idx ?? ""}${chartPart(state, p)}`;
      return withText && u.body !== null && u.body.body.paragraphs.length === 1
        ? `${head}|${paragraphLine(state, u.body, 0)}`
        : head;
    }
  }
}

/** Every anchor of the map with the unit it names in the deck, or null where it names none. */
export function unitsOf(
  bound: BoundDeck,
  anchors: readonly AnchorId[],
): Map<AnchorId, Unit | null> {
  return new Map(anchors.map((a) => [a, unitIn(bound, a)] as const));
}
