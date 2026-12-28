// The words of a diagram that both changed: each shape's by itself, by the shape's id in the diagram.
import type { OpenDocument } from "@agentic-office/contracts";
import type { SlideKey } from "@agentic-office/types";
import type { Act, Place } from "../deck-compare/acts.ts";
import { piecesIn } from "../deck-compare/pair-pieces.ts";
import { diagramPoints, writeDiagramPoint } from "../deck-diagrams/index.ts";
import { readDeck, type PieceModel } from "../pml/index.ts";
import { joinedText } from "../threeway/index.ts";
import type { Merge } from "./merge.ts";

/** The words that shapes of a diagram of now are to have. */
export interface DiagramAsk {
  readonly slide: SlideKey;
  readonly shape: number;
  readonly words: readonly { readonly id: string; readonly text: string }[];
}

/** What theirs did to a diagram's words, for the one now has made of it; null where a shape came or went, or cannot be written by itself. */
export function wordsAsked(m: Merge, act: Act, slide: SlideKey, [base, theirs, now]: readonly [PieceModel, PieceModel, PieceModel], at: Place): DiagramAsk | null {
  const points = (doc: OpenDocument, p: PieceModel): Map<string, string> => new Map(diagramPoints(doc, p).map((x) => [x.id, x.text] as const));
  const doc = m.now.s.doc;
  const [B, T, N] = [points(m.rule.a.s.doc, base), points(m.theirs.s.doc, theirs), points(doc, now)];
  const did = [...T].filter(([id, text]) => B.get(id) !== text);
  if (T.size !== B.size || did.some(([id]) => !B.has(id) || !N.has(id))) return null;
  const words = did.map(([id, text]) => ({ id, ...joinedText(B.get(id) ?? "", text, N.get(id) ?? "", m.prefer) }));
  if (words.some(({ id, text }) => text !== N.get(id) && !writeDiagramPoint(doc, now, id, text).ok)) return null;
  for (const { clashes } of words) for (const c of clashes) m.clash(act, at, c.stands);
  return { slide, shape: now.fileId, words: words.filter(({ id, text }) => text !== N.get(id)) };
}

export function withDiagrams(doc: OpenDocument, asks: readonly DiagramAsk[]): { readonly doc: OpenDocument } | { readonly why: string } {
  let at = doc;
  for (const ask of asks)
    for (const { id, text } of ask.words) {
      const read = readDeck(at);
      if (!read.ok) return { why: read.refusal.detail };
      const piece = piecesIn(read.model.slides.find((s) => s.key === ask.slide)?.pieces ?? []).find((p) => p.piece.fileId === ask.shape);
      if (piece === undefined) return { why: "the diagram is not where it was" };
      const made = writeDiagramPoint(at, piece.piece, id, text);
      if (!made.ok) return { why: `a diagram's words cannot be written: ${made.detail}` };
      at = made.doc;
    }
  return { doc: at };
}
