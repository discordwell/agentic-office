// A word a box breaks inside itself whatever the measures here are off by: one its text area cannot hold even as wide as
// a drawing's own widths could make it. A viewer sees "N" over "o", so it is a fault for as long as it stands: the
// piece's ⚑ in every layout of the folder, an open's too, its line with no `fits`, and one of the deck's faults
// (faults.ts) until it is mended. The ⚑ names the word and, where the piece has the room, the width that keeps it whole.
import { brokenWord, fitShare, layoutBody, packMetrics, textAreaInset, type BodyFit } from "@agentic-office/service/core/fit";
import { plainText } from "@agentic-office/service/core/pieces";
import type { DeckModel, PieceModel, SlideModel, TextBody } from "@agentic-office/service/core/pml";
import { oneLine } from "@agentic-office/service/ao/deck";
import type { Emu } from "@agentic-office/types";
import { oneLineWidth } from "./one-line.ts";

const IN = 914_400;
const QUOTED = 60;

/** Where a text is laid out: its slide, its piece's path and, in a table, its cell. */
export interface LaidAt {
  readonly deck: DeckModel;
  readonly slide: SlideModel;
  readonly path: readonly number[];
}

/** The word paragraph `i` breaks inside itself in a box `w` wide; null for none. */
function brokenAt(c: LaidAt, text: TextBody, body: BodyFit, i: number, w: number): string | null {
  const para = text.paragraphs[i];
  if (para === undefined) return null;
  const at = body.cell === undefined ? { piece: c.path } : { piece: c.path, cell: body.cell };
  const laid = layoutBody(text, { ...body.box, w: Math.round(w) as Emu }, c.deck, c.slide, at, packMetrics());
  return brokenWord(plainText(para), laid.counts[i] ?? []);
}

/** The words `text`, laid out as `body`, surely breaks inside themselves, by their paragraph's index. */
export function surelyBroken(c: LaidAt, text: TextBody, body: BodyFit): Map<number, string> {
  const share = fitShare(body.layout.metrics);
  return new Map(
    text.paragraphs.flatMap((para, i): [number, string][] => {
      if (brokenWord(plainText(para), body.layout.counts[i] ?? []) === null) return [];
      const word = brokenAt(c, text, body, i, body.box.w / share);
      return word === null ? [] : [[i, word]];
    }),
  );
}

/** Whether ao knows where in the piece's shape its words may stand. */
export const areaKnown = (p: PieceModel): boolean => textAreaInset(p, p.box.w, p.box.h) !== null;

/** The piece's `w` that keeps the words of paragraph `i` whole, where the slide has the room; else "". */
function wideEnough(c: LaidAt, p: PieceModel, text: TextBody, body: BodyFit, i: number): string {
  const lines = (w: number): number => (brokenAt(c, text, body, i, w) === null ? 1 : 2);
  const w = oneLineWidth(p, c.path, c.slide.pieces, c.deck.size.cx, body.box.w, lines);
  return typeof w === "number" ? `; \`w ${((p.box.w + w - body.box.w) / IN).toFixed(2)}\` keeps it whole` : "";
}

/** The ⚑ of a word that paragraph `i` of piece `p` breaks inside itself. */
export function brokenFlag(c: LaidAt, p: PieceModel, body: BodyFit, i: number, word: string): string {
  const para = p.text?.paragraphs[i];
  const words = para === undefined ? "" : oneLine(plainText(para));
  const said = words.length > QUOTED ? `${words.slice(0, QUOTED).trimEnd()}…` : words;
  return `⚑ "${said}" breaks "${word}" inside the word, which is wider than its box: give it a larger w, a smaller \`text N pt\`, or a shorter word${p.text === null ? "" : wideEnough(c, p, p.text, body, i)}`;
}

const BROKEN = /^ *⚑ (?:"(?:.*)"|column \d+) breaks "([^"]+)" inside the word, which (?:is wider than its box|needs a column [\d.]+ in wide|is longer than its upright (?:box|cell))/u;

/** The word a folder's ⚑ line says its piece breaks; null for any other line. */
export const brokenIn = (line: string): string | null => BROKEN.exec(line)?.[1] ?? null;
