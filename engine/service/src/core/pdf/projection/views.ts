// The pieces a read's windows are cut from: every field line, every page with its blocks, every note, built once per
// read in the arm's view. fb groups fields under their sections in reading order; plain lists them by page, then top
// to bottom and left to right, with no sections.
import type {
  FieldLine,
  FieldModel,
  FormView,
  NoteLine,
  PageView,
  PdfViewSwitches,
} from "@agentic-office/contracts";
import type { AnchorId, Rect } from "@agentic-office/types";
import { levelLine, quoted } from "../notes/level.ts";
import { boxNamed, NOTE_AFTER, NOTE_ON, placeNamed } from "../notes/names.ts";
import { displaySize, type PdfModel } from "../read/index.ts";
import { fieldLine, viewName } from "./fields.ts";
import { pageView } from "./pages.ts";

export interface ReadPieces {
  readonly fields: readonly { readonly line: FieldLine; readonly section: string | null }[];
  readonly pages: readonly PageView[];
  readonly pageLines: readonly PageView[];
  readonly notes: readonly NoteLine[];
}

/**
 * The field a note is on, on the note's page: the field its /NM names, as pdf.annotate writes it (notes/write.ts), else
 * the widget that holds the centre of the note's box.
 */
function fieldUnder(model: PdfModel, n: PdfModel["notes"][number]): FieldModel | null {
  const fields = model.form?.fields ?? [];
  const at = n.ours ? (n.nm?.indexOf(NOTE_ON) ?? -1) : -1;
  const named =
    at < 0 ? undefined : fields.find((f) => f.fullName === n.nm?.slice(at + NOTE_ON.length));
  if (named !== undefined) return named;
  const x = (n.rect.x0 + n.rect.x1) / 2;
  const y = (n.rect.top + n.rect.bottom) / 2;
  const holds = (r: Rect): boolean =>
    x >= r.x0 - 1 && x <= r.x1 + 1 && y >= r.top - 1 && y <= r.bottom + 1;
  return fields.find((f) => f.widgets.some((w) => w.page === n.page && holds(w.rect))) ?? null;
}

/** Where on its page a note stands: the line level with its top, and how far down that is, as a new note's line says. */
function placeOf(page: PdfModel["pages"][number], rect: Rect): NonNullable<NoteLine["place"]> {
  const level = levelLine(page, rect);
  const down = Math.round((100 * rect.top) / displaySize(page).h);
  const percent = Math.min(100, Math.max(0, down));
  return { level: level === null ? null : quoted(level), percent };
}

export function noteLineOf(
  model: PdfModel,
  n: PdfModel["notes"][number],
  arm: PdfViewSwitches,
): NoteLine {
  const page = model.pages.find((p) => p.key === n.page);
  const at = n.ours ? placeNamed(n.nm) : null;
  // A note written inside a place the page prints for an answer is on that place, as a value is on its field.
  const place = at === null ? undefined : page?.places[at];
  const f = fieldUnder(model, n);
  const box = n.ours ? boxNamed(n.nm) : null;
  const known = n.on ?? place ?? f ?? box ?? n.point ?? n.replyTo;
  return {
    anchor: n.anchor,
    page: model.pages.findIndex((p) => p.key === n.page) + 1,
    kind: n.kind,
    author: n.author,
    date: n.modified === null ? null : n.modified.slice(0, 10),
    on: n.on?.quoted ?? null,
    place: known !== null || page === undefined ? null : placeOf(page, n.rect),
    field:
      place !== undefined
        ? { anchor: place.anchor, name: place.label }
        : f === null
          ? null
          : { anchor: f.anchor, name: viewName(f, arm) },
    text: n.text,
    replyTo: n.replyTo,
    group: n.group,
    point: n.point,
    ours: n.ours,
    box: box === null ? null : (page?.darkBoxes[box]?.anchor ?? null),
    after: n.ours && (n.nm?.endsWith(NOTE_AFTER) ?? false),
    ink: n.ink,
  };
}

/** Plain's order: page, then the first widget's top, then its left edge. */
function byPlace(model: PdfModel, a: FieldModel, b: FieldModel): number {
  const page = (f: FieldModel): number =>
    model.pages.findIndex((p) => p.key === f.widgets[0]?.page);
  const r = (f: FieldModel): { top: number; x0: number } => f.widgets[0]?.rect ?? { top: 0, x0: 0 };
  return page(a) - page(b) || r(a).top - r(b).top || r(a).x0 - r(b).x0;
}

export function readPieces(model: PdfModel, arm: PdfViewSwitches): ReadPieces {
  const fields = model.form?.fields ?? [];
  const byAnchor = new Map<AnchorId, FieldModel>(fields.map((f) => [f.anchor, f]));
  const sectionOf = new Map<AnchorId, string>();
  for (const s of model.form?.sections ?? []) for (const a of s.fields) sectionOf.set(a, s.title);
  const ordered = arm.view === "plain" ? [...fields].sort((a, b) => byPlace(model, a, b)) : fields;
  return {
    fields: ordered.map((f) => ({
      line: fieldLine(f, model, byAnchor, arm),
      section: arm.view === "plain" ? null : (sectionOf.get(f.anchor) ?? null),
    })),
    pages: model.pages.map((_, i) => pageView(model, i, arm, true)),
    pageLines: model.pages.map((_, i) => pageView(model, i, arm, false)),
    notes: model.notes.map((n) => noteLineOf(model, n, arm)),
  };
}

/** The form view of the fields on `pages` but those in `omit`, consecutive fields of one page and section in a group. */
export function formViewOf(
  pieces: ReadPieces,
  pages: ReadonlySet<number>,
  complete: boolean,
  omit: ReadonlySet<AnchorId>,
): FormView {
  const sections: { page: number; title: string | null; fields: FieldLine[] }[] = [];
  for (const f of pieces.fields) {
    if (!pages.has(f.line.page) || omit.has(f.line.anchor)) continue;
    const last = sections.at(-1);
    if (last !== undefined && last.page === f.line.page && last.title === f.section)
      last.fields.push(f.line);
    else sections.push({ page: f.line.page, title: f.section, fields: [f.line] });
  }
  return { sections, complete };
}
