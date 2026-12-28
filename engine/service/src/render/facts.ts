// What a drawn page shows, read from the converted PDF through the PdfEngine: its size, its text lines from
// PDFium's characters, its drawn objects, and how far any character runs past the page's edge. The layout notes
// are computed from these facts alone, and from pixels where a fact needs them.
import type { EngineDoc, PageLines, ShownPage } from "@agentic-office/contracts";
import type { LayoutNote, PageLegend } from "@agentic-office/contracts/render";
import type { Rect } from "@agentic-office/types";
import { isGenerated } from "../core/pdf/read/spaces.ts";
import { displaySize, type PageNode } from "../core/pdf/read/pages.ts";
import { pageLines, readIn, textOf, visibleLines } from "./lined/index.ts";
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

const shownOf = (node: PageNode): ShownPage => ({ ...displaySize(node), rotate: node.rotate });

/** A page's visible lines alone, as drawnPage gives them: their words, and where each stands as a share of its height. */
export interface LinedPage extends PageLines {
  /** From 1. */
  readonly page: number;
  /** Its height in points. */
  readonly high: number;
}

/** Worked out where the engine reads the page's characters, where it can: they are many times what is asked of them. */
export async function linedPage(engine: EngineDoc, node: PageNode, index: number): Promise<LinedPage> {
  const shown = shownOf(node);
  const { lines, feet, tops } = (await engine.lined?.(index, shown)) ?? pageLines(await engine.chars(index), shown);
  return { page: index + 1, lines, feet, tops, high: shown.h };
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
  const lines = visibleLines(chars, shownOf(node)).map((l, order) => ({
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
