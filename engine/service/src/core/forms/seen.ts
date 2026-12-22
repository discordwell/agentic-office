// A slide's pieces as a person sees them: each top-level piece with its box, what it draws, and the size, weight, face
// and colour most of its words show. The reading of a deck's forms (read.ts) starts from these.
import type { Box } from "@agentic-office/types";
import { paragraphText } from "../pieces/members.ts";
import { effectiveRun, type DeckModel, type PieceModel, type SlideModel } from "../pml/index.ts";

export const IN = 914_400;

export interface WordsLook {
  readonly words: string;
  readonly sizePt: number;
  readonly bold: boolean;
  readonly face: string;
  readonly rgb: string;
  readonly paragraphs: number;
}

export interface Seen {
  readonly slide: SlideModel;
  /** The slide's place in the deck, from 0. */
  readonly index: number;
  /** The piece's place among the slide's top-level pieces, back to front. */
  readonly at: number;
  readonly piece: PieceModel;
  readonly box: Box;
  /** Null for a piece with no words of its own; a group's words are its members'. */
  readonly look: WordsLook | null;
  /** Its geometry, fill and image, or its members': two pieces that draw alike read the same. */
  readonly draws: string;
}

const fillKey = (p: PieceModel): string =>
  typeof p.fill === "string" ? p.fill : JSON.stringify("rgb" in p.fill ? p.fill.rgb : p.fill);

const drawn = (p: PieceModel): string =>
  p.kind === "group"
    ? `(${p.children.map(drawn).join(" ")})`
    : [p.kind, p.geometry ?? "", fillKey(p), p.picture?.media ?? "", p.outline ? "line" : ""].join("|");

/** Every word of a piece, a group's members' too. */
export const wordsIn = (p: PieceModel): string =>
  [...(p.text?.paragraphs ?? []).map(paragraphText), ...p.children.map(wordsIn)].join(" ").replace(/\s+/gu, " ").trim();

/** Whether its words are a figure or a count set large, as a divider's number or a share beside a chart. */
export const isFigure = (s: Seen): boolean =>
  s.look !== null && s.look.sizePt >= 24 && s.look.words.length <= 9 && /^\W{0,2}\d[\d.,\s]*\p{L}{0,3}\W{0,2}$/u.test(s.look.words);

/** The look most characters of the piece's text show. */
function lookOf(deck: DeckModel, slide: SlideModel, at: number, p: PieceModel): WordsLook | null {
  const paragraphs = p.text?.paragraphs ?? [];
  const votes = new Map<string, { look: Omit<WordsLook, "words" | "paragraphs">; n: number }>();
  paragraphs.forEach((para, i) =>
    para.runs.forEach((r, k) => {
      if (r.kind !== "text" && r.kind !== "field") return;
      const n = r.text.trim().length;
      if (n === 0) return;
      const e = effectiveRun(deck, slide, { piece: [at] }, i, k);
      const look = { sizePt: e.sizePt, bold: e.bold, face: e.face, rgb: e.color.rgb };
      const key = JSON.stringify(look);
      votes.set(key, { look, n: (votes.get(key)?.n ?? 0) + n });
    }),
  );
  const won = [...votes.values()].sort((a, b) => b.n - a.n)[0];
  return won === undefined
    ? null
    : { ...won.look, words: wordsIn(p), paragraphs: paragraphs.filter((x) => paragraphText(x).trim() !== "").length };
}

export const seenOn = (deck: DeckModel, slide: SlideModel, index: number): Seen[] =>
  slide.pieces.flatMap((piece, at) =>
    piece.hidden || piece.boxFrom === "none"
      ? []
      : [{ slide, index, at, piece, box: piece.box, look: lookOf(deck, slide, at, piece), draws: drawn(piece) }],
  );

export const right = (b: Box): number => b.x + b.w;
export const bottom = (b: Box): number => b.y + b.h;
export const near = (a: number, b: number, by = 0.1): boolean => Math.abs(a - b) <= by * IN;
export const sameBox = (a: Box, b: Box, by = 0.1): boolean =>
  near(a.x, b.x, by) && near(a.y, b.y, by) && near(a.w, b.w, by) && near(a.h, b.h, by);
/** Whether `b` lies in `a`, but for a little. */
export const holds = (a: Box, b: Box, by = 0.05): boolean =>
  b.x >= a.x - by * IN && b.y >= a.y - by * IN && right(b) <= right(a) + by * IN && bottom(b) <= bottom(a) + by * IN;
export const meets = (a: Box, b: Box): boolean =>
  a.x < right(b) && b.x < right(a) && a.y < bottom(b) && b.y < bottom(a);

export function around(boxes: readonly Box[]): Box {
  const x = Math.min(...boxes.map((b) => b.x));
  const y = Math.min(...boxes.map((b) => b.y));
  return { x, y, w: Math.max(...boxes.map(right)) - x, h: Math.max(...boxes.map(bottom)) - y } as Box;
}
