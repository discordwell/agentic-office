// What a widget's box holds of its page's print, which a several-line value is laid out clear of: the rules that cross
// it and the lines of text inside it or under its top edge. Each is given as heights in points up from the box's
// bottom; a turned widget's drawing is measured otherwise: none.
import type { WidgetModel } from "@agentic-office/contracts";
import type { PdfModel } from "../read/index.ts";

/** Each thin horizontal path of the page over at least half the box's width and inside its height. */
export function rulesIn(model: PdfModel, w: WidgetModel): number[] {
  const page = model.pages.find((p) => p.key === w.page);
  if (page === undefined || w.look.rotate !== 0) return [];
  const r = w.rect;
  return page.rules.flatMap((rule) => {
    const across = Math.min(rule.x1, r.x1) - Math.max(rule.x0, r.x0);
    const y = (rule.top + rule.bottom) / 2;
    return across >= (r.x1 - r.x0) / 2 && y > r.top + 0.5 && y < r.bottom - 0.5
      ? [r.bottom - y]
      : [];
  });
}

/** The bottom and top of each seen line of text that reaches into the box, clipped to it. */
export function printIn(model: PdfModel, w: WidgetModel): number[] {
  const page = model.pages.find((p) => p.key === w.page);
  if (page === undefined || w.look.rotate !== 0) return [];
  const r = w.rect;
  return page.lines.flatMap((l) => {
    const across = Math.min(l.rect.x1, r.x1) - Math.max(l.rect.x0, r.x0);
    if (l.invisible || across <= 0) return [];
    if (l.rect.bottom <= r.top + 0.5 || l.rect.top >= r.bottom - 0.5) return [];
    return [r.bottom - Math.min(r.bottom, l.rect.bottom), r.bottom - Math.max(r.top, l.rect.top)];
  });
}
