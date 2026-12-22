// A placeholder made for one figure, its text at 60 pt or more over a line that says what the figure means, that is
// given the whole sentence: its words run over the title, and a smaller size makes a slide of one long blue sentence.
// Its overflow's ⚑ line says what goes where instead of a size: the figure alone in it and the sentence on the line
// under it, as the two lines to write.
import type { PieceView } from "@agentic-office/contracts";
import {
  layoutOf,
  levelSize,
  placeholderName,
  type DeckModel,
  type PieceModel,
  type SlideModel,
} from "@agentic-office/service/core/pml";
import { oneLine } from "@agentic-office/service/ao/deck";

/** A placeholder whose text is this large, in points, holds a figure, no sentence. */
const FIGURE_PT = 60;
/** What the line under it takes at its size: about two lines of a slide's width. */
const LINE_CHARS = 170;

const NUMBER = String.raw`\d+(?:[.,\u00A0]\d+)*`;
const SCALE = String.raw`(?:\s?%|\s?(?:thousand|million|billion|bn|k|m)\b|\s(?:in|of|out of)\s\d+\b)`;
const LEADING = new RegExp(String.raw`^[$£€¥]?\s?[-+−]?${NUMBER}${SCALE}?(?=\s|$)`, "iu");
/** A figure inside a sentence: money or a share, else any number that is no year. */
const INSIDE = [
  new RegExp(String.raw`[$£€¥]\s?${NUMBER}${SCALE}?|${NUMBER}\s?%`, "iu"),
  new RegExp(String.raw`(?<![\w.,])(?!(?:19|20)\d\d\b)${NUMBER}${SCALE}?(?![\w%])`, "iu"),
];

/** The figure a sentence turns on, and the words that go under it; null where it has no figure or nothing else. */
export function figureIn(words: string): { readonly figure: string; readonly rest: string } | null {
  const first = LEADING.exec(words)?.[0];
  if (first !== undefined) {
    const rest = words.slice(first.length).trim();
    return rest === "" ? null : { figure: first.trim(), rest };
  }
  const inside = INSIDE.map((re) => re.exec(words)?.[0]).find((m) => m !== undefined);
  return inside === undefined ? null : { figure: inside.trim(), rest: words };
}

/** The sentences that fit the line under the figure, the first in any case, and whether some are left over. */
function fitting(rest: string): { readonly line: string; readonly more: boolean } {
  const [first = "", ...others] = rest.split(/(?<=[.!?])\s+/u);
  let line = first;
  for (const [i, s] of others.entries()) {
    if (line.length + s.length + 1 > LINE_CHARS) return { line, more: i < others.length };
    line = `${line} ${s}`;
  }
  return { line, more: false };
}

const parasOf = (v: PieceView): readonly { readonly anchor: string | null; readonly text: string }[] =>
  v.units.flatMap((u) => u.paragraphs.map((p) => ({ anchor: p.anchor ?? u.anchor, text: p.text })));

/** How `v` comes to hold these words alone: its first paragraph's line as the file writes it, else its own line's end. */
function written(v: PieceView, words: string): string {
  const anchor = parasOf(v)[0]?.anchor ?? null;
  return anchor === null
    ? `end the \`{${v.anchor}} ${v.placeholder ?? v.label} ·\` line with \`: ${words}\``
    : `write \`{${anchor}} ${words}\``;
}

interface SlidePieces {
  readonly deck: DeckModel;
  readonly slide: SlideModel;
  readonly viewOf: (m: PieceModel) => PieceView | null;
}

/** What to write under the figure: on the slide's own takeaway, or as a new line where it has none. */
function underIt(c: SlidePieces, said: { readonly line: string; readonly more: boolean }): string {
  const m = c.slide.pieces.find((p) => placeholderName(c.deck, c.slide, p) === "takeaway");
  const v = m === undefined ? null : c.viewOf(m);
  const left = said.more ? ["the other sentences in the notes"] : [];
  if (v === null) return [`write \`takeaway: ${said.line}\` on a line of its own`, ...left].join(", ");
  const has = parasOf(v).some((p) => p.text.trim() !== "");
  const now = has ? ["what that line says now in the notes or on a slide of its own"] : [];
  return [written(v, said.line), ...left, ...now].join(", ");
}

/** What an overflowing figure's place asks for in place of a text size; null for any other piece. */
function oneFigure(c: SlidePieces, m: PieceModel, index: number): string | null {
  const v = c.viewOf(m);
  if (v?.fit?.status !== "overflows" || m.placeholder === null || m.text === null) return null;
  if (["title", "ctrTitle"].includes(m.placeholder.type)) return null;
  if (layoutOf(c.deck, c.slide)?.placeholders.some((p) => p.name === "takeaway") !== true) return null;
  if ((levelSize(c.deck, c.slide, { piece: [index] }, 1) ?? 0) < FIGURE_PT) return null;
  const paras = parasOf(v).filter((p) => p.text.trim() !== "");
  const found = figureIn(oneLine(paras.map((p) => p.text.trim()).join(" ")));
  if (found === null) return ": this place is for one figure: write it alone here, and the sentence on the takeaway's line";
  const only = paras.length > 1 ? " as its one line" : "";
  return `: one figure stands alone here, its sentence on the takeaway's line: ${written(v, found.figure)}${only}, and ${underIt(c, fitting(found.rest))}`;
}

/** What each such piece of the deck asks for, by its view. */
export const oneFigures = (
  deck: DeckModel,
  viewOf: (m: PieceModel) => PieceView | null,
): ReadonlyMap<PieceView, string> =>
  new Map(
    deck.slides.flatMap((slide) =>
      slide.pieces.flatMap((m, i) => {
        const [v, said] = [viewOf(m), oneFigure({ deck, slide, viewOf }, m, i)];
        return v === null || said === null ? [] : [[v, said] as const];
      }),
    ),
  );
