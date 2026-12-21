// A note on a form field whose printed cell has no free place beside it: its icon goes over the end of the field's own
// box that the value leaves empty, clear of the value's drawn words, of printed text and of every other field, so a
// reader takes it for that field's and not for the next cell's. Its value is the one the save draws there, in the box
// as the save leaves it. Where the value fills the box the icon goes further off, and `besideOther` names the field it
// then sits nearer than its own, which the receipt says. Display space.
import type { FieldModel, WidgetModel } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { place, type Drawing } from "../fill/appearance.ts";
import type { FieldDrawn } from "../fill/build.ts";
import { drawFont, textWidth } from "../fill/fonts.ts";
import type { ObjectDoc } from "../objects/index.ts";
import { drawnValue } from "../projection/index.ts";
import type { PageModel, PdfModel } from "../read/index.ts";
import { BESIDE, bounds, contentOn, drawnNote, FOOT, type MarkPlace } from "./place.ts";

/** A display rectangle, as a mark's box is. */
type Area = MarkPlace["box"];

/** Between the value's last letter and the icon, as between an icon and printed words (place.ts TEXT_GAP). */
const CLEAR = 6;
/** From the page's edge, as place.ts keeps. */
const EDGE = 4;

const overlaps = (a: Area, b: Area): boolean =>
  a.x0 < b.x1 && b.x0 < a.x1 && a.top < b.bottom && b.top < a.bottom;
const gapOf = (a: Area, b: Area): number =>
  Math.hypot(
    Math.max(0, b.x0 - a.x1, a.x0 - b.x1),
    Math.max(0, b.top - a.bottom, a.top - b.bottom),
  );
const same = (a: Area, b: Area): boolean =>
  a.x0 === b.x0 && a.x1 === b.x1 && a.top === b.top && a.bottom === b.bottom;

/** What a text or combo field shows as it stands; null for another kind, whose look this does not lay out. */
function shownNow(f: FieldModel): Drawing | null {
  const v = f.value;
  if (f.kind === "text")
    return { kind: "text", text: v.v === "text" ? drawnValue(v.text, f.format).text : "" };
  if (f.kind !== "combo") return null;
  const chosen = v.v === "chosen" ? v.exports[0] : undefined;
  const row = f.choices.find((c) => c.export === chosen);
  return { kind: "text", text: chosen === undefined ? "" : (row?.shown ?? chosen) };
}

/**
 * The span of the box its value's words are drawn across, the box's full height: the save's drawing where it draws
 * the field, else its value as it stands; null when it draws none. A look this cannot lay out, on a turned page or in
 * a font the form does not give, counts as filling the box.
 */
function valueInk(
  doc: ObjectDoc,
  page: PageModel,
  f: FieldModel,
  w: WidgetModel,
  d: Drawing | null,
): Area | null {
  if (d?.kind !== "text" || page.rotate !== 0 || w.look.rotate !== 0) return w.rect;
  if (d.text.trim() === "") return null;
  const font = drawFont(doc, w.look.fontName);
  if (font === null) return w.rect;
  const laid = place(font, f, w, d);
  const xs = laid.runs.flatMap((r) => [r.x, r.x + textWidth(font, r.codes, laid.size)]);
  if (xs.length === 0) return null;
  const [x0, x1] = [w.rect.x0 + Math.min(...xs), w.rect.x0 + Math.max(...xs)];
  return { ...w.rect, x0, x1 };
}

/** The lefts an icon may take over the box: wholly over it from either end inward, then hanging past an end. */
function lefts(box: Area): number[] {
  const out: number[] = [];
  for (let k = 0; k <= box.x1 - box.x0 - FOOT; k++) out.push(box.x1 - FOOT - k, box.x0 + k);
  for (let k = 1; k <= FOOT / 2; k++) out.push(box.x1 - FOOT + k, box.x0 - k);
  return out;
}

/** The tops that keep an icon over the box's height, its middle on the box's middle first. */
function tops(box: Area): number[] {
  const [a, b] = [Math.min(box.top, box.bottom - FOOT), Math.max(box.top, box.bottom - FOOT)];
  const mid = (a + b) / 2;
  const out = [mid];
  for (let d = 0.5; d <= (b - a) / 2; d += 0.5) out.push(mid - d, mid + d);
  return out;
}

/**
 * The icon over the end of the field's box its value leaves empty: clear of the value's words, the page's printed
 * text, other fields, notes and the marks in `taken`; clear of drawn lines too where it can be, else over one. Null
 * when the value leaves no end of the box free.
 */
export function atFieldEnd(
  doc: ObjectDoc,
  model: PdfModel,
  page: PageModel,
  field: FieldModel,
  drawn: FieldDrawn | undefined,
  taken: readonly Area[],
): MarkPlace | null {
  const w = drawn?.widget ?? field.widgets[0];
  if (w === undefined || w.page !== page.key) return null;
  const box = w.rect;
  const ink = valueInk(doc, page, drawn?.field ?? field, w, drawn?.drawing ?? shownNow(field));
  const near = {
    x0: box.x0 - FOOT,
    top: box.top - FOOT,
    x1: box.x1 + FOOT,
    bottom: box.bottom + FOOT,
  };
  const notes = model.notes.filter((n) => n.page === page.key).map((n) => drawnNote(n.rect));
  const value = ink === null ? [] : [{ ...ink, x0: ink.x0 - CLEAR, x1: ink.x1 + CLEAR }];
  const own = field.widgets.map((x) => x.rect);
  const all = [...contentOn(model, page), ...notes, ...taken]
    .filter((r) => overlaps(r, near) && !own.some((o) => same(o, r)))
    .concat(value);
  const lines = new Set<Area>(page.strokes);
  const area = bounds(page);
  const onPage = (c: Area): boolean =>
    c.x0 >= area.x0 + EDGE &&
    c.top >= area.top + EDGE &&
    c.x1 <= area.x1 - EDGE &&
    c.bottom <= area.bottom - EDGE;
  for (const ink of [all, all.filter((r) => !lines.has(r))])
    for (const x0 of lefts(box))
      for (const top of tops(box)) {
        const c = { x0, top, x1: x0 + FOOT, bottom: top + FOOT };
        if (onPage(c) && !ink.some((r) => overlaps(r, c))) return { page, box: c, where: "end" };
      }
  return null;
}

/**
 * The other field a mark sits nearer than its own, by their boxes and the printed labels the page gives each; null
 * when its own is nearest.
 */
export function besideOther(
  model: PdfModel,
  page: PageModel,
  field: FieldModel,
  mark: Area,
): AnchorId | null {
  const boxes = (model.form?.fields ?? []).flatMap((f) =>
    f.widgets
      .filter((w) => w.page === page.key)
      .map((w) => ({ anchor: f.anchor, d: gapOf(mark, w.rect) })),
  );
  const labels = page.labelLines.flatMap((l) => {
    const line = page.lines[l.line];
    if (line === undefined) return [];
    return l.fields.map((anchor) => ({ anchor, d: gapOf(mark, line.rect) }));
  });
  const all = [...boxes, ...labels];
  const own = Math.min(...all.filter((p) => p.anchor === field.anchor).map((p) => p.d));
  const other = all.filter((p) => p.anchor !== field.anchor).sort((a, b) => a.d - b.d)[0];
  return other !== undefined && other.d < own ? other.anchor : null;
}

/** A mark beside its field, as the receipt says with no distance: within BESIDE of it, and nearer it than any other. */
export function atField(model: PdfModel, page: PageModel, field: FieldModel, mark: Area): boolean {
  const boxes = field.widgets.filter((w) => w.page === page.key).map((w) => gapOf(mark, w.rect));
  return Math.min(...boxes) <= BESIDE && besideOther(model, page, field, mark) === null;
}
