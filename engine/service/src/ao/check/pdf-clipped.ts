// Words that a page's own content cuts away by the clip it sets before it draws them, as a figure taken out of another page
// brings along all that stood round it. Nobody sees them, so none of them stands on what the page shows or past its edge.
import { point, walkContent } from "../../core/pdf/content/walk.ts";
import type { ObjectDoc } from "../../core/pdf/objects/index.ts";
import { contentStreams } from "../../core/pdf/read/pages.ts";
import { pageTree, toDisplayPoint, type PageModel, type TextLine } from "../../core/pdf/read/index.ts";

interface Away {
  readonly ch: string;
  /** The middle of its width, and its baseline, in display space. */
  readonly x: number;
  readonly y: number;
}

/** So far, in points, may a letter that is read stand from where the content puts it. */
const NEAR = { x: 1, y: 3 };
/** How high over its baseline, as a share of its size, the middle of a letter lies. */
const MIDDLE = 0.35;
/** The letters of a page that its content cuts away, in the order it draws them. */
export function clippedOn(doc: ObjectDoc, p: PageModel): readonly Away[] {
  const node = pageTree(doc).find((n) => n.key === p.key);
  if (node === undefined) return [];
  const out: Away[] = [];
  walkContent(doc, contentStreams(doc, node).map((s) => doc.decoded(s)), node.resources, {
    show: ({ state: { font, clip, size, scale }, start, glyphs }) => {
      if (font === null || clip === null) return;
      for (const g of glyphs) {
        const half = ((font.width(g.code) / 1000) * size * scale) / 2;
        const { x, y } = point(start, g.x + half, MIDDLE * size);
        if (x >= clip[0] && x <= clip[2] && y >= clip[1] && y <= clip[3]) continue;
        const base = point(start, g.x + half, 0);
        out.push({ ch: font.char(g.code) ?? "", ...toDisplayPoint(node, base.x, base.y) });
      }
    },
    mark: () => undefined,
    paint: () => undefined,
    enters: () => true,
  });
  return out;
}

/** A page without the lines that its content cuts away, whole or in part; the page itself where there are none. */
export function lessClipped(p: PageModel, away: readonly Away[]): PageModel {
  if (away.length === 0) return p;
  const rows = Map.groupBy(away.keys(), (k) => Math.round(away[k]?.y ?? 0));
  const near = Array.from({ length: 2 * NEAR.y + 1 }, (_, k) => k - NEAR.y);
  const standsAs = (ch: string, x: number, y: number): number[] =>
    near.flatMap((by) => rows.get(Math.round(y) + by) ?? []).filter((k) => away[k]?.ch === ch && Math.abs((away[k]?.x ?? Infinity) - x) <= NEAR.x);
  // One letter may happen to stand where the same one is cut away: two that the content draws one after the other do not.
  const isCut = (l: TextLine): boolean => {
    const letters = l.spans.flatMap((s) => Array.from(s.text, (ch, k) => ({ ch, x: ((s.xs[2 * k] ?? 0) + (s.xs[2 * k + 1] ?? 0)) / 2, y: l.base - s.rise }))).filter((c) => c.ch.trim() !== "");
    const found = new Set(letters.flatMap((c) => standsAs(c.ch, c.x, c.y)));
    return found.size > 0 && (letters.length === 1 || [...found].some((k) => found.has(k + 1)));
  };
  const lines = p.lines.filter((l) => !isCut(l));
  return lines.length === p.lines.length ? p : { ...p, lines };
}
