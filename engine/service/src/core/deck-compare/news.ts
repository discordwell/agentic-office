// What one version of a deck put in, by what it says: a comparison of the other version with the deck both come from knows
// it there, as when the two were joined before, and does not take it for something of the old deck written anew.
import type { SlideKey } from "@agentic-office/types";
import type { DeckModel, SlideModel, TextBody } from "../pml/index.ts";
import { plainText } from "../pieces/text.ts";
import type { DeckDiff } from "./deck.ts";
import { piecesIn, wordsIn, type PieceAt } from "./pair-pieces.ts";
import type { SideCtx } from "./ctx.ts";
import type { BodyDiff } from "./text.ts";

export interface News {
  /** The words of each new slide, by its id. */
  readonly slides: ReadonlyMap<SlideKey, string>;
  /** The boxes as they are written, but for their ids. */
  readonly boxes: ReadonlySet<string>;
  readonly lines: ReadonlySet<string>;
  /** The words of rows and of columns, a cell after the other. */
  readonly cells: ReadonlySet<string>;
}

/** What stands between the cells of a row's or a column's words. */
export const BETWEEN = " ⇥ ";
export const wordsOfSlide = (s: SlideModel): string => piecesIn(s.pieces).map((p) => wordsIn(p.piece)).join("\n");
export const bareBox = (side: SideCtx, { piece }: PieceAt): string => side.tokens(piece.src.part).source.slice(piece.src.from, piece.src.to).replace(/<p:cNvPr id="\d+"/gu, "");

/** `d`: from the deck both come from to the version. */
export function newsOf(d: DeckDiff): News {
  const deck: DeckModel = d.ctx.b.s.deck;
  const [boxes, lines, cells] = [new Set<string>(), new Set<string>(), new Set<string>()];
  const body = (diff: BodyDiff | null, text: TextBody | null): void => {
    for (const n of diff?.added ?? []) {
      const said = text?.paragraphs[n] === undefined ? "" : plainText(text.paragraphs[n]);
      if (said.trim() !== "") lines.add(said);
    }
  };
  for (const s of d.slides) {
    for (const p of s.sheet.added) boxes.add(bareBox(d.ctx.b, p));
    if (typeof s.notes !== "string") body(s.notes, deck.slides[s.b]?.notes?.body ?? null);
    for (const p of s.sheet.pieces) {
      const { text, table } = p.b.piece;
      body(p.body, text);
      if (p.table === null || table === null) continue;
      const words = (r: number, c: number): string => (table.rows[r]?.cells[c]?.text.paragraphs ?? []).map(plainText).join("↵");
      for (const r of p.table.rows.added) cells.add(table.cols.map((_, c) => words(r, c)).join(BETWEEN));
      for (const c of p.table.cols.added) cells.add(table.rows.map((_, r) => words(r, c)).join(BETWEEN));
    }
  }
  return { slides: new Map(d.added.flatMap((k) => (deck.slides[k] === undefined ? [] : [[deck.slides[k].key, wordsOfSlide(deck.slides[k])] as const]))), boxes, lines, cells };
}
