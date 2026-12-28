// A PDF's lines of Hebrew and Arabic as they are read. The reader takes a line's characters from left to right, which
// spells such words backwards; here each line's characters are put in reading order (bidi.ts). Where most of the PDF's
// letters run to the left, its pages are mirrored too, so that a line starts, a column comes first and a margin or a
// tab is measured from the right, as in a Word file whose paragraphs run right to left: what reads the pages after
// this needs to know one direction only. A PDF with no such letters is given back as it is.
import type { Rect } from "@agentic-office/types";
import type { PageModel, PdfModel, TextLine, TextSpan } from "../../core/pdf/read/index.ts";
import { inOrder, type Drawn } from "../../core/pdf/read/bidi.ts";
import { displaySize } from "../../core/pdf/read/pages.ts";
import { letterCounts, runsLeft } from "../../core/styles/direction.ts";

export interface Directed {
  readonly model: PdfModel;
  /** Most of its letters run to the left: its pages are mirrored. */
  readonly mirrored: boolean;
}

interface Glyph extends Drawn {
  readonly span: TextSpan | null;
  readonly hidden: boolean;
}

/** A line's characters with where each is drawn; a space no span draws stands between its neighbours. */
function glyphsOf(line: TextLine): Glyph[] {
  const text = line.text;
  const out: Glyph[] = [];
  const put = (ch: string, k: number, span: TextSpan | null, x0: number, x1: number): void => {
    const hidden = line.covered.some((c) => k >= c.from && k < c.to);
    // A letter's form for its place in a word, as some fonts name it, is the letter; one sign may stand for two.
    for (const c of /[\ufb1d-\ufdff\ufe70-\ufefc]/u.test(ch) ? ch.normalize("NFKC") : [ch]) out.push({ ch: c, span, hidden, x0, x1, rise: span?.rise ?? 0 });
  };
  let i = 0;
  let x = line.rect.x0;
  for (const span of line.spans)
    for (let k = 0; k < span.text.length; k++) {
      const [x0, x1] = [span.xs[2 * k] ?? x, span.xs[2 * k + 1] ?? x];
      for (; i < text.length && text[i] !== span.text[k] && /\s/u.test(text[i] ?? ""); i++) put(text[i] ?? "", i, null, x, x0);
      if (text[i] !== span.text[k]) continue;
      put(text[i] ?? "", i, span, x0, x1);
      i++;
      x = x1;
    }
  for (; i < text.length; i++) put(text[i] ?? "", i, null, x, x);
  return out;
}

/** A line's words in the order they are read: Hebrew's and Arabic's from the right. */
export function readText(line: TextLine): string {
  if (!runsLeft(line.text)) return line.text;
  const { left, right } = letterCounts(line.text);
  return inOrder(glyphsOf(line), left > right).map((g) => g.ch).join("").trim();
}

/** The stretches of a line no gap wider than most of a letter's height parts, and the wide spaces between them. */
function stretches(glyphs: readonly Glyph[]): Glyph[][] {
  const out: Glyph[][] = [];
  let last: Glyph | null = null;
  for (const g of glyphs) {
    const wide = 0.8 * (g.span?.size ?? last?.span?.size ?? 10);
    const gap = /\s/u.test(g.ch) && g.x1 - g.x0 > wide;
    const cur = out.at(-1);
    if (cur === undefined || gap || last === null || g.x0 - last.x1 > wide) out.push([g]);
    else cur.push(g);
    // Nothing joins a wide space.
    if (gap) out.push([]);
    last = g;
  }
  return out.filter((s) => s.length > 0);
}

const mirror = (r: Rect, w: number): Rect => ({ ...r, x0: w - r.x1, x1: w - r.x0 });

/** The glyphs in runs of one span, each in the place of the one drawn there, `at` left to right. */
function spansOf(glyphs: readonly Glyph[], at: readonly (readonly [number, number])[], w: number | null): TextSpan[] {
  const runs: { span: TextSpan; text: string; xs: number[] }[] = [];
  glyphs.forEach((g, k) => {
    if (g.span === null) return;
    const [x0, x1] = at[k] ?? [g.x0, g.x1];
    const run = runs.at(-1);
    if (run !== undefined && run.span === g.span) {
      run.text += g.ch;
      run.xs.push(x0, x1);
    } else runs.push({ span: g.span, text: g.ch, xs: [x0, x1] });
  });
  return runs.map(({ span, text, xs }) => ({
    ...span,
    text,
    xs,
    rect: { ...(w === null ? span.rect : mirror(span.rect, w)), x0: xs[0] ?? 0, x1: xs.at(-1) ?? 0 },
  }));
}

/** The characters a box hides, as stretches of the line's text. */
function coveredIn(glyphs: readonly Glyph[]): TextLine["covered"] {
  const out: { from: number; to: number }[] = [];
  let at = 0;
  for (const g of glyphs) {
    const last = out.at(-1);
    const to = at + g.ch.length;
    if (g.hidden && last?.to === at) last.to = to;
    else if (g.hidden) out.push({ from: at, to });
    at = to;
  }
  return out;
}

/** A line in reading order; `w`, the page's width, mirrors it. `left`: whether a stretch of it runs to the left. */
function readLine(line: TextLine, left: (s: string) => boolean, w: number | null): TextLine {
  // One set up or down the page is not read here, only placed.
  if (line.dir !== 0) return w === null ? line : { ...line, rect: mirror(line.rect, w) };
  const glyphs = glyphsOf(line);
  const parts = stretches(glyphs).map((s) => inOrder(s, left(s.map((g) => g.ch).join(""))));
  const read = (w === null ? parts : parts.reverse()).flat();
  const places = glyphs.map((g): [number, number] => (w === null ? [g.x0, g.x1] : [w - g.x1, w - g.x0]));
  return {
    ...line,
    rect: w === null ? line.rect : mirror(line.rect, w),
    text: read.map((g) => g.ch).join(""),
    spans: spansOf(read, w === null ? places : places.reverse(), w),
    covered: coveredIn(read),
  };
}

/** Whether words run to the left: most of their letters do, or in a PDF that does so (`mirrored`) a fifth of them. */
export function leftward(text: string, mirrored: boolean): boolean {
  const { left, right } = letterCounts(text);
  return mirrored ? left >= 0.2 * (left + right) && (left > 0 || right === 0) : left > right;
}

/** A block's lines, those that stand on one baseline by where they start. */
function startFirst(block: readonly number[], lines: readonly TextLine[]): number[] {
  const rows: number[][] = [];
  for (const i of block) {
    const [last, line] = [lines[rows.at(-1)?.[0] ?? -1], lines[i]];
    if (last !== undefined && line !== undefined && Math.abs(last.base - line.base) <= 2) rows.at(-1)?.push(i);
    else rows.push([i]);
  }
  return rows.flatMap((r) => r.sort((a, b) => (lines[a]?.rect.x0 ?? 0) - (lines[b]?.rect.x0 ?? 0)));
}

/** A page's lines in reading order, those of a paragraph all in its direction; a table's cells each in its own. */
function readPage(page: PageModel, mirrored: boolean): PageModel {
  const w = mirrored ? displaySize(page).w : null;
  const words = new Map<number, string>();
  for (const b of page.blocks)
    if (b.kind !== "table") {
      const text = b.lines.map((i) => page.lines[i]?.text ?? "").join(" ");
      for (const i of b.lines) words.set(i, text);
    }
  const lines = page.lines.map((l, k) => {
    const whole = words.get(k);
    return readLine(l, (s) => leftward(whole ?? s, mirrored), w);
  });
  if (w === null) return { ...page, lines };
  return {
    ...page,
    lines,
    blocks: page.blocks.map((b) => ({ ...b, rect: mirror(b.rect, w), lines: startFirst(b.lines, lines) })),
    rules: page.rules.map((r) => mirror(r, w)),
    fills: page.fills.map((r) => ({ ...r, ...mirror(r, w) })),
    strokes: page.strokes.map((r) => ({ ...r, ...mirror(r, w) })),
    stamps: page.stamps.map((s) => ({
      ...s,
      rect: mirror(s.rect, w),
      parts: s.parts.map((p) => ({ ...p, x0: w - p.x1, x1: w - p.x0 })).reverse(),
    })),
  };
}

/** Words drawn from left to right as they are read, and words as they are read as a page draws them. */
export function turnedWords(text: string): string {
  const { left } = letterCounts(text);
  if (left === 0) return text;
  const glyphs = [...text].map((ch, k) => ({ ch, x0: k, x1: k + 1 }));
  return inOrder(glyphs, leftward(text, false)).map((g) => g.ch).join("");
}

/** The PDF's model with its Hebrew and Arabic words as they are read. */
export function inReadingOrder(model: PdfModel): Directed {
  const { left, right } = letterCounts(model.pages.flatMap((p) => p.lines.map((l) => l.text)).join(" "));
  if (left === 0) return { model, mirrored: false };
  const mirrored = left > right;
  return { model: { ...model, pages: model.pages.map((p) => readPage(p, mirrored)) }, mirrored };
}
