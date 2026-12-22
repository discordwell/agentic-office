// The words a deck's masters and layouts draw on its slides beside the placeholders: a paragraph of a shape there, in a
// group too, that stands on the slide. One text drawn in several places is one entry, as a person changes it: once, for
// every slide that shows it. The anchor is made of the first place it stands in, so new words keep it.
import type { AnchorId, OpId, PartName, ProposalId } from "@agentic-office/types";
import { mintForOp } from "../anchors/mint.ts";
import { partKey } from "../opc/index.ts";
import type { DeckModel, PieceModel } from "../pml/index.ts";
import { hasText } from "./members.ts";
import { plainText } from "./text.ts";

export interface DrawnPlace {
  readonly part: PartName;
  /** The label of the master, or of the master whose layout it is. */
  readonly master: string;
  /** Null on the master itself. */
  readonly layout: string | null;
  readonly piece: PieceModel;
  /** The paragraph's index in the piece's text. */
  readonly paragraph: number;
  /** Whether the piece is a member of a group. */
  readonly inGroup: boolean;
}

export interface DrawnWords {
  readonly anchor: AnchorId;
  readonly words: string;
  readonly at: readonly DrawnPlace[];
}

/** A template's hints stand beside the slide, where no slide draws them. */
const onSlide = (deck: DeckModel, { box: b }: PieceModel): boolean =>
  b.x < deck.size.cx && b.y < deck.size.cy && b.x + b.w > 0 && b.y + b.h > 0;

function worded(deck: DeckModel, pieces: readonly PieceModel[], inGroup: boolean): Omit<DrawnPlace, "part" | "master" | "layout">[] {
  return pieces.flatMap((piece) => {
    if (piece.placeholder !== null || piece.hidden || piece.alternate || !onSlide(deck, piece)) return [];
    const own = (piece.text?.paragraphs ?? []).flatMap((p, paragraph) => (hasText(p) ? [{ piece, paragraph, inGroup }] : []));
    return [...own, ...worded(deck, piece.children, true)];
  });
}

export function drawnWords(deck: DeckModel): DrawnWords[] {
  const places = deck.masters.flatMap((m) => [
    ...worded(deck, m.shapes, false).map((x) => ({ ...x, part: m.part, master: m.label, layout: null })),
    ...m.layouts.flatMap((l) =>
      worded(deck, l.shapes, false).map((x) => ({ ...x, part: l.part, master: m.label, layout: l.name })),
    ),
  ]);
  const by = new Map<string, DrawnPlace[]>();
  for (const at of places) {
    const p = at.piece.text?.paragraphs[at.paragraph];
    const words = p === undefined ? "" : plainText(p);
    by.set(words, [...(by.get(words) ?? []), at]);
  }
  const issued = new Set<AnchorId>();
  return [...by].map(([words, at]) => {
    const { part = "", piece, paragraph = 0 } = at[0] ?? {};
    const key = `words:${partKey(part as PartName)}\u0000${piece?.fileId ?? 0}\u0000${paragraph}`;
    const anchor = mintForOp(key as ProposalId, 0 as OpId, 0, issued);
    issued.add(anchor);
    return { anchor, words, at };
  });
}
