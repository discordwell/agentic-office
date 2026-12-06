// What the Word notes measure on the drawn pages: the context they read, lengths and quotes as a note says them,
// and each table's drawn extent on each page.
import type { Rect } from "@agentic-office/types";
import type { DrawnLine, DrawnPage } from "./facts.ts";
import type { Placement } from "./place.ts";
import type { WordLayout } from "./word-types.ts";

export interface NoteContext {
  readonly pages: readonly DrawnPage[];
  readonly body: readonly (readonly DrawnLine[])[];
  readonly placed: Placement;
  readonly layout: WordLayout;
}

/** Past the page's edge by less than this, in points, a drawing is not noted. */
export const EDGE_SLACK = 1;
export const length = (pt: number): string =>
  `${((pt * 2.54) / 72).toFixed(1)} cm (${(pt / 72).toFixed(1)} in)`;
export const quote = (text: string): string =>
  JSON.stringify(text.length > 60 ? `${text.slice(0, 60)}…` : text);

function union(rects: readonly Rect[]): Rect {
  return {
    x0: Math.min(...rects.map((r) => r.x0)),
    top: Math.min(...rects.map((r) => r.top)),
    x1: Math.max(...rects.map((r) => r.x1)),
    bottom: Math.max(...rects.map((r) => r.bottom)),
  };
}

/** A table's borders and fills stand at most this far, in points, above its first line or below its last. */
const BORDER_REACH = 6;

/** An object drawn wholly within the band's height: a page border or a shape beside the table reaches past it. */
const within = (r: Rect, band: Rect): boolean =>
  r.top >= band.top - BORDER_REACH && r.bottom <= band.bottom + BORDER_REACH;

export interface TableExtent {
  readonly table: string;
  readonly page: number;
  readonly rect: Rect;
  /** It reaches the page's edge, where the converter stops drawing it: how far it runs past is not known. */
  readonly cut: "left" | "right" | null;
}

/** Each table's drawn extent on each page: its cells' placed lines, and the lines, fills and cut glyphs in their
 * band. */
export function tableExtents(ctx: NoteContext): TableExtent[] {
  const out: TableExtent[] = [];
  for (const t of ctx.layout.tables) {
    const byPage = new Map<number, Rect[]>();
    for (const b of ctx.layout.blocks) {
      const at = ctx.placed.located.get(b.anchor);
      if (b.cell?.table !== t.anchor || at === undefined) continue;
      for (const l of ctx.placed.linesIn(at.from, at.to))
        byPage.set(l.page, [...(byPage.get(l.page) ?? []), l.line.rect]);
    }
    for (const [page, rects] of byPage) {
      const p = ctx.pages[page - 1];
      if (p === undefined) continue;
      const band = union(rects);
      const drawn = p.objects
        .filter((o) => (o.kind === "path" || o.kind === "shading") && within(o.rect, band))
        .map((o) => o.rect);
      const rect = union([...rects, ...drawn]);
      const cutGlyphs = p.cut.filter((r) => within(r, band));
      const right = rect.x1 >= p.w - EDGE_SLACK || cutGlyphs.some((r) => r.x1 > p.w);
      const left = rect.x0 <= EDGE_SLACK || cutGlyphs.some((r) => r.x0 < 0);
      out.push({ table: t.anchor, page, rect, cut: right ? "right" : left ? "left" : null });
    }
  }
  return out;
}
