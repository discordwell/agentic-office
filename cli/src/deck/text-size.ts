// A piece's text size on its line: `text 18 pt`, or `text 18–24 pt` where its words are drawn at several, the smallest
// and the largest, those its words take from their place among them. A line shows it where some of its words state a
// size of their own; a save reads one size, or the smallest and the largest, and keeps the larger words larger.
import { sizedRuns } from "@agentic-office/service/core/pieces";
import type { DeckModel, PieceModel, SlideModel, TextAt, TextBody } from "@agentic-office/service/core/pml";
import { q } from "./change.ts";

const N = String.raw`\d+(?:\.\d+)?`;
export const TEXT_SIZE: RegExp = new RegExp(`^text (${N}) pt$`, "u");
const TEXT_SIZES = new RegExp(`^text (${N}) ?[–-] ?(${N}) pt$`, "u");

/** The size fact of a piece's line, of any form. */
export const sizeFact = (facts: readonly string[]): string | undefined =>
  facts.find((f) => /^text \d/u.test(f));

/** What a size fact asks: its smallest and largest size, one number twice for one; null for no size. */
export function sizesIn(fact: string): { readonly from: number; readonly to: number } | null {
  const one = TEXT_SIZE.exec(fact)?.[1];
  if (one !== undefined) return { from: Number(one), to: Number(one) };
  const m = TEXT_SIZES.exec(fact);
  if (m === null) return null;
  const [a, b] = [Number(m[1]), Number(m[2])];
  return { from: Math.min(a, b), to: Math.max(a, b) };
}

/** A size fact as a line shows it. */
export const sizeText = (from: number, to: number): string =>
  `text ${from === to ? from : `${from}–${to}`} pt`;

/**
 * Why a `text …` fact that is no one size is not written where words take one, a new piece's or a table's: the range
 * ao shows of words that have several, or no size; each says to write one, as `example`.
 */
export function noSize(fact: string, example: string, whose = "a new piece's"): string {
  if (!TEXT_SIZES.test(fact)) return `${q(fact)} is no text size: write one size, as \`${example}\``;
  const shown = `${q(fact)} is the sizes of words that have several, as ao shows them`;
  return `${shown}; a save gives ${whose} words one size: write one, as \`${example}\``;
}

interface Placed {
  readonly deck: DeckModel;
  readonly slide: SlideModel;
  readonly path: readonly number[];
}

const statedOf = (body: TextBody): number[] =>
  body.paragraphs
    .flatMap((x) => x.runs)
    .flatMap((r) => (r.kind === "math" || r.props.size === undefined ? [] : [r.props.size / 100]));

/** The sizes a piece's words are drawn at where one of them states its own, the smallest and the largest; else null. */
function factOf(p: Placed, piece: PieceModel): string | null {
  const bodies: (readonly [TextBody, TextAt])[] = [
    ...(piece.text === null ? [] : [[piece.text, { piece: p.path }] as const]),
    ...(piece.table?.rows.flatMap((row, r) =>
      row.cells.flatMap((c, k) =>
        c.hMerge || c.vMerge ? [] : [[c.text, { piece: p.path, cell: [r, k] }] as const],
      ),
    ) ?? []),
  ];
  const stated = bodies.flatMap(([body]) => statedOf(body));
  if (stated.length === 0) return null;
  const runs = bodies.flatMap(([body, at]) => sizedRuns(p.deck, p.slide, at, body));
  if (runs.length > 0 && !runs.some((r) => r.own)) return null;
  // A piece with no words yet shows the size its blank ones state.
  const pts = runs.length > 0 ? runs.map((r) => r.pt) : stated;
  return sizeText(Math.min(...pts), Math.max(...pts));
}

/** The size fact of each piece of slide i whose words state one, a group's members included. */
export function sizeFacts(deck: DeckModel, i: number): Map<PieceModel, string> {
  const slide = deck.slides[i];
  const out = new Map<PieceModel, string>();
  const walk = (pieces: readonly PieceModel[], base: readonly number[]): void => {
    for (const [k, p] of pieces.entries()) {
      const path = [...base, k];
      const fact = slide === undefined ? null : factOf({ deck, slide, path }, p);
      if (fact !== null) out.set(p, fact);
      walk(p.children, path);
    }
  };
  walk(slide?.pieces ?? [], []);
  return out;
}
