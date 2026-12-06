// A form's sections and its reading order. A section is the tag tree's Sect or Part with its heading, else the
// nearest line above a field on its page that starts with "Part" or "Section", is set at 1.15 times the page's body
// size or more, or is bold, else the smallest ruled box around the field and another, titled by its first line, at
// its top; a line some field's label used is never a section. Fields are listed by page, then section, then top to
// bottom, then left to right.
import type { FormSection } from "@agentic-office/contracts";
import type { AnchorId, Rect } from "@agentic-office/types";
import type { Piece } from "./page-text.ts";

export const HEADING_SIZE = 1.15;
const LETTERS = 4;
/** A box's title sits within this many ems of its top edge. */
export const TITLE_LINES = 2;

export interface SectionHead {
  readonly key: string;
  readonly title: string;
  /** 0-based page. */
  readonly page: number;
  readonly top: number;
  readonly from: FormSection["from"];
}

/** The lines of a page that can head a section: each as its pieces joined. */
export function headingLines(
  pieces: readonly Piece[],
  body: number,
  used: ReadonlySet<number>,
  bands: readonly Rect[],
): { readonly line: number; readonly title: string; readonly rect: Rect }[] {
  const byLine = new Map<number, Piece[]>();
  for (const p of pieces) byLine.set(p.line, [...(byLine.get(p.line) ?? []), p]);
  const out: { line: number; title: string; rect: Rect }[] = [];
  for (const [line, ps] of byLine) {
    if (used.has(line)) continue;
    const title = ps.map((p) => p.text).join(" ");
    const rect = {
      x0: Math.min(...ps.map((p) => p.rect.x0)),
      top: Math.min(...ps.map((p) => p.rect.top)),
      x1: Math.max(...ps.map((p) => p.rect.x1)),
      bottom: Math.max(...ps.map((p) => p.rect.bottom)),
    };
    const letters = title.match(/\p{L}/gu)?.length ?? 0;
    if (letters < LETTERS) continue;
    const onWidgetBand = bands.some(
      (b) => Math.min(b.bottom, rect.bottom) - Math.max(b.top, rect.top) > 0,
    );
    const named = /^(?:Part|Section)\b/iu.test(title);
    const large = ps.every((p) => p.size >= HEADING_SIZE * body);
    const bold = ps.every((p) => p.bold);
    if (named || (!onWidgetBand && (large || bold))) out.push({ line, title, rect });
  }
  return out;
}

/**
 * The smallest ruled box that holds the widget and another but not every widget of the page, as a frame does, whose
 * first line inside sits at its top, over the widget: that line titles the box's fields.
 */
export function boxHeading(
  pieces: readonly Piece[],
  boxes: readonly Rect[],
  widgets: readonly Rect[],
  used: ReadonlySet<number>,
  widget: Rect,
): { readonly line: number; readonly title: string; readonly rect: Rect } | null {
  const holds = (b: Rect, r: Rect): boolean =>
    b.x0 <= r.x0 + 1 && b.x1 >= r.x1 - 1 && b.top <= r.top + 1 && b.bottom >= r.bottom - 1;
  const area = (b: Rect): number => (b.x1 - b.x0) * (b.bottom - b.top);
  const ruled = boxes
    .filter((b) => {
      const held = widgets.filter((w) => holds(b, w)).length;
      return holds(b, widget) && held >= 2 && held < widgets.length;
    })
    .sort((a, b) => area(a) - area(b));
  for (const b of ruled) {
    const within = pieces
      .filter((p) => holds(b, p.rect) && !used.has(p.line))
      .sort((p, q) => p.rect.top - q.rect.top);
    const first = within[0];
    if (first === undefined || first.rect.bottom > widget.top + 1) continue;
    if (first.rect.top - b.top > TITLE_LINES * first.size) continue;
    const line = within.filter((p) => p.line === first.line);
    const title = line.map((p) => p.text).join(" ");
    if ((title.match(/\p{L}/gu)?.length ?? 0) >= LETTERS)
      return { line: first.line, title, rect: first.rect };
  }
  return null;
}

/** The heading line nearest above a widget that starts left of the widget's right edge. */
export function nearestHeading<T extends { readonly rect: Rect }>(
  heads: readonly T[],
  widget: Rect,
): T | null {
  let best: T | null = null;
  for (const h of heads)
    if (h.rect.bottom <= widget.top + 2 && h.rect.x0 <= widget.x1)
      if (best === null || h.rect.bottom > best.rect.bottom) best = h;
  return best;
}

export interface Placed {
  readonly anchor: AnchorId;
  /** Where its first widget sits, or null for a field with no widget on a page. */
  readonly at: { readonly page: number; readonly rect: Rect } | null;
  readonly section: SectionHead | null;
}

/** Reading order: by page, then section, then top to bottom (one band reads left to right). */
export function readingOrder(fields: readonly Placed[]): Placed[] {
  const sectionTop = (f: Placed): number => (f.section === null ? -1 : f.section.top);
  return [...fields].sort((a, b) => {
    if (a.at === null || b.at === null) return (a.at === null ? 1 : 0) - (b.at === null ? 1 : 0);
    if (a.at.page !== b.at.page) return a.at.page - b.at.page;
    const s = sectionTop(a) - sectionTop(b);
    if (s !== 0 && (a.section?.key ?? "") !== (b.section?.key ?? "")) return s;
    const ra = a.at.rect;
    const rb = b.at.rect;
    const band = Math.min(ra.bottom, rb.bottom) - Math.max(ra.top, rb.top);
    const sameBand = band >= 0.5 * Math.min(ra.bottom - ra.top, rb.bottom - rb.top);
    return sameBand ? ra.x0 - rb.x0 : ra.top - rb.top;
  });
}

/** The sections in reading order, each with its fields in that order. */
export function sectionsOf(ordered: readonly Placed[]): FormSection[] {
  const out: FormSection[] = [];
  const byKey = new Map<
    string,
    { title: string; page: number; fields: AnchorId[]; from: FormSection["from"] }
  >();
  for (const f of ordered) {
    const s = f.section;
    if (s === null) continue;
    let entry = byKey.get(s.key);
    if (entry === undefined) {
      entry = { title: s.title, page: s.page + 1, fields: [], from: s.from };
      byKey.set(s.key, entry);
      out.push(entry);
    }
    entry.fields.push(f.anchor);
  }
  return out;
}
