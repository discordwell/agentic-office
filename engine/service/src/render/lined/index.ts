// The visible lines of a drawn page's characters: their words in the order they are read, and where each line stands.
// Apart from facts.ts, as PDFium's worker works them out where it reads the characters (engine/runtime's
// pdfium-worker.ts), and loads nothing it does not need for that.
import type { EngineDoc, PageLines, ShownPage } from "@agentic-office/contracts";
import { inOrder, type Drawn } from "../../core/pdf/read/bidi.ts";
import { asDrawn, linesDrawnApart } from "../../core/pdf/read/drawn-apart.ts";
import { placedChars, type LineInfo, type PlacedChar } from "../../core/pdf/read/lines.ts";
import { letterCounts, runsLeft } from "../../core/styles/direction.ts";

type Chars = Awaited<ReturnType<EngineDoc["chars"]>>;

/** A line's characters in the order they are read, its blanks between them: Hebrew's and Arabic's from the right. */
export function readIn(l: LineInfo): readonly Drawn[] {
  let [at, x] = [0, l.rect.x0];
  const glyphs = l.chars.flatMap(({ c }): Drawn[] => {
    const blank = l.text.startsWith(c.ch, at) ? "" : " ";
    at += blank.length + c.ch.length;
    const own = { ch: c.ch, x0: c.rect.x0, x1: c.rect.x1 };
    const before = { ch: blank, x0: x, x1: own.x0 };
    x = own.x1;
    return blank === "" ? [own] : [before, own];
  });
  if (!runsLeft(l.text)) return glyphs;
  const { left, right } = letterCounts(l.text);
  return inOrder(glyphs, left > right);
}
export const textOf = (l: LineInfo): string =>
  (runsLeft(l.text) ? readIn(l).map((g) => g.ch).join("") : l.text).trim();

/** The character of a line that is drawn first. */
const firstDrawn = (l: LineInfo): PlacedChar | undefined =>
  l.chars.reduce<PlacedChar | undefined>((first, p) => (first === undefined || asDrawn(p, first) < 0 ? p : first), undefined);

/** The visible lines of a page's characters, in the order the converter wrote them. */
export function visibleLines(chars: Chars, shown: ShownPage): LineInfo[] {
  const placed = placedChars(chars, shown);
  return linesDrawnApart(chars, placed, null)
    .filter((l) => !l.invisible && l.text.trim() !== "")
    .map((l) => ({ l, first: firstDrawn(l) }))
    .sort((a, b) => (a.first === undefined || b.first === undefined ? 0 : asDrawn(a.first, b.first)))
    .map(({ l }) => l);
}

/** They as a reader of whole files asks them: their words, and where each stands as a share of the page's height. */
export function pageLines(chars: Chars, shown: ShownPage): PageLines {
  const lines = visibleLines(chars, shown);
  return {
    lines: lines.map(textOf),
    feet: lines.map((l) => l.rect.bottom / shown.h),
    tops: lines.map((l) => l.rect.top / shown.h),
  };
}
