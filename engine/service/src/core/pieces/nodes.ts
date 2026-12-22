// The units of a deck an anchor can name, in document order: each slide in presentation order; its own node; each
// piece in spTree order with its bullet groups, paragraphs, cells row by row and members depth first; then its notes
// and their paragraphs. `required` says the unit gets an anchor: a piece or a cell of one paragraph stands for it,
// and a bullet group has its own only when its body holds more than one unit. This order is the one the first
// version mints in, so the fixture's goldens name the same anchors.
import type { DeckNodeKind, SlideKey } from "@agentic-office/types";
import { onceForSlide, type DeckModel, type PieceModel, type SlideModel } from "../pml/index.ts";
import { bodyUnits } from "./groups.ts";

export interface DeckNode {
  readonly slide: SlideKey;
  readonly kind: DeckNodeKind;
  /** As DeckAnchorEntry.path. A bullet group's is its first paragraph's. */
  readonly path: readonly number[];
  readonly required: boolean;
  /** A bullet group's paragraphs, first to last. */
  readonly span?: readonly [number, number];
}

function pieceNodes(
  deck: DeckModel,
  slide: SlideModel,
  p: PieceModel,
  path: readonly number[],
  kind: "piece" | "member",
): DeckNode[] {
  const key = slide.key;
  const out: DeckNode[] = [{ slide: key, kind, path, required: true }];
  const paragraphs = p.text?.paragraphs.length ?? 0;
  if (p.text !== null) {
    const units = bodyUnits(deck, slide, path);
    for (const u of units) {
      if (u.group !== null)
        out.push({
          slide: key,
          kind: "bullet_group",
          path: [...path, u.group.first],
          required: units.length > 1,
          span: [u.group.first, u.group.last],
        });
      for (let i = u.first; i <= u.last; i++)
        out.push({ slide: key, kind: "paragraph", path: [...path, i], required: paragraphs > 1 });
    }
  }
  p.table?.rows.forEach((row, r) =>
    row.cells.forEach((cell, c) => {
      out.push({ slide: key, kind: "cell", path: [...path, r, c], required: true });
      const n = cell.text.paragraphs.length;
      for (let i = 0; i < n; i++)
        out.push({ slide: key, kind: "paragraph", path: [...path, r, c, i], required: n > 1 });
    }),
  );
  p.children.forEach((child, j) =>
    out.push(...pieceNodes(deck, slide, child, [...path, j], "member")),
  );
  return out;
}

export function slideNodes(deck: DeckModel, slide: SlideModel): readonly DeckNode[] {
  return onceForSlide(deck, slide, "nodes", () => nodesOf(deck, slide));
}

function nodesOf(deck: DeckModel, slide: SlideModel): DeckNode[] {
  const key = slide.key;
  const notes = slide.notes?.body?.paragraphs.length ?? 0;
  return [
    { slide: key, kind: "slide", path: [], required: true },
    ...slide.pieces.flatMap((p, i) => pieceNodes(deck, slide, p, [i], "piece")),
    { slide: key, kind: "notes", path: [-1], required: true },
    ...Array.from({ length: notes }, (_, i): DeckNode => ({
      slide: key,
      kind: "paragraph",
      path: [-1, i],
      required: true,
    })),
  ];
}

export function deckNodes(deck: DeckModel): DeckNode[] {
  return deck.slides.flatMap((s) => slideNodes(deck, s));
}

/** The key that names a node in a map: its slide, its kind and its path. */
export function nodeKey(slide: SlideKey, kind: DeckNodeKind, path: readonly number[]): string {
  return `${slide}|${kind}|${path.join(".")}`;
}
