// What a drawn page shows, read from the converted PDF through the PdfEngine: its size, its text lines from
// PDFium's characters, its drawn objects, and how far any character runs past the page's edge. The layout notes
// are computed from these facts alone, and from pixels where a fact needs them.
import type { EngineDoc } from "@agentic-office/contracts";
import type { LayoutNote, PageLegend } from "@agentic-office/contracts/render";
import type { Rect } from "@agentic-office/types";
import { inOrder, type Drawn } from "../core/pdf/read/bidi.ts";
import { asDrawn, linesDrawnApart } from "../core/pdf/read/drawn-apart.ts";
import { placedChars, type LineInfo } from "../core/pdf/read/lines.ts";
import { isGenerated } from "../core/pdf/read/spaces.ts";
import { displaySize, type PageNode } from "../core/pdf/read/pages.ts";
import { letterCounts, runsLeft } from "../core/styles/direction.ts";
import { normal } from "./pages.ts";

/** Points, display space: origin top left, y down. */
export interface DrawnLine {
  readonly text: string;
  readonly rect: Rect;
  /** The baseline. */
  readonly base: number;
  /** Its place among the page's lines, in the order the converter wrote them. */
  readonly order: number;
  /** Its most common font size as drawn, in points. */
  readonly size: number;
  /**
   * Each character of `normal(text)` (pages.ts), its left then its right: where on the line a match of the text falls,
   * when one line holds the words of two pieces side by side.
   */
  readonly xs: Float32Array;
}

export interface DrawnObject {
  readonly kind: "text" | "image" | "path" | "shading" | "form";
  readonly rect: Rect;
  /** A path's colours, "#rrggbb", where it fills or strokes. */
  readonly fill: string | null;
  readonly stroke: string | null;
}

export interface DrawnPage {
  /** From 1. */
  readonly page: number;
  readonly w: number;
  readonly h: number;
  /** The visible text lines, in the order the converter wrote them. */
  readonly lines: readonly DrawnLine[];
  readonly objects: readonly DrawnObject[];
  /** The characters that run past the page's left or right edge, as drawn: what is cut off. */
  readonly cut: readonly Rect[];
}

/** What a format reads of its drawn pages: each page's legend, the layout notes but the count, and block pages. */
export interface PagesRead {
  readonly legend: readonly PageLegend[];
  readonly notes: readonly LayoutNote[];
  /** A deck's hidden slides, and whether the drawing holds them; null for a file with none. */
  readonly hidden: { readonly count: number; readonly drawn: boolean } | null;
  /** The page a block starts on; for a block not found in the pages, the page of the block before it. */
  pageOf(anchor: string): number;
}

const isSpace = (ch: string): boolean => /^\s*$/u.test(ch);
/** A glyph whose box passes the page's edge by less than this, in points, is not cut. */
const EDGE = 1;

type Chars = Awaited<ReturnType<EngineDoc["chars"]>>;

/** A line's characters in the order they are read, its blanks between them: Hebrew's and Arabic's from the right. */
function readIn(l: LineInfo): readonly Drawn[] {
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
const textOf = (l: LineInfo): string =>
  (runsLeft(l.text) ? readIn(l).map((g) => g.ch).join("") : l.text).trim();

/** The visible lines of a page's characters, in the order the converter wrote them. */
function visibleLines(chars: Chars, node: PageNode) {
  const placed = placedChars(chars, { ...displaySize(node), rotate: node.rotate });
  return linesDrawnApart(chars, placed, new Map())
    .filter((l) => !l.invisible && l.text.trim() !== "")
    .map((l) => ({ l, first: l.chars.toSorted(asDrawn)[0] }))
    .sort((a, b) => (a.first === undefined || b.first === undefined ? 0 : asDrawn(a.first, b.first)))
    .map(({ l }) => l);
}

/** A page's visible lines alone, as drawnPage gives them: their words, and where each stands as a share of its height. */
export interface LinedPage {
  /** From 1. */
  readonly page: number;
  readonly lines: readonly string[];
  readonly feet: readonly number[];
  readonly tops: readonly number[];
  /** Its height in points. */
  readonly high: number;
}

export async function linedPage(
  engine: EngineDoc,
  node: PageNode,
  index: number,
): Promise<LinedPage> {
  const { h } = displaySize(node);
  const lines = visibleLines(await engine.chars(index), node);
  return {
    page: index + 1,
    lines: lines.map(textOf),
    feet: lines.map((l) => l.rect.bottom / h),
    tops: lines.map((l) => l.rect.top / h),
    high: h,
  };
}

/** One page's facts. */
export async function drawnPage(
  engine: EngineDoc,
  node: PageNode,
  index: number,
): Promise<DrawnPage> {
  const { w, h } = displaySize(node);
  const chars = await engine.chars(index);
  const objects = await engine.objects(index);
  const lines = visibleLines(chars, node).map((l, order) => ({
    text: textOf(l),
    rect: l.rect,
    base: l.base,
    order,
    size: l.size,
    xs: Float32Array.from(
      readIn(l).flatMap((g) => Array.from({ length: normal(g.ch).length }, () => [g.x0, g.x1]).flat()),
    ),
  }));
  const cut = chars
    .filter((c) => !isGenerated(c) && !isSpace(c.ch) && c.mode !== 3)
    .filter((c) => c.rect.x0 < -EDGE || c.rect.x1 > w + EDGE)
    .map((c) => c.rect);
  return {
    page: index + 1,
    w,
    h,
    lines,
    objects: objects.map((o) => ({ kind: o.kind, rect: o.rect, fill: o.fill, stroke: o.stroke })),
    cut,
  };
}
