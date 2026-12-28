// Every field's printed label and section, read page by page. Each page's pieces are cut by its widgets: a piece inside
// a widget is that widget's hint, and the rest are the text the place rules read. Each widget's own left or right text
// is taken first, so no other widget reads it from above or below.
import type { EngineDoc, FieldLabel } from "@agentic-office/contracts";
import type { AnchorId, ObjRef, Rect } from "@agentic-office/types";
import type { ObjectDoc } from "../objects/index.ts";
import type { FormRead, PageModel, PageNode } from "../read/index.ts";
import { shapeLabel, wordsOf } from "./label-text.ts";
import { findLabel } from "./labels.ts";
import { ownWords } from "./own-words.ts";
import { bodySizeOf, pageText, type Piece } from "./page-text.ts";
import { captionOf } from "./place-captions.ts";
import { PagePlaces, type PlaceWidget } from "./place.ts";
import {
  boxHeading,
  headingLines,
  nearestHeading,
  type Placed,
  type SectionHead,
} from "./sections.ts";
import { readTags, type TagIndex } from "./tags.ts";
import { flagsOf, tooltipOf } from "./fields.ts";
import type { FieldBase, WidgetPlace } from "./widgets.ts";

export interface FieldPlaces {
  readonly labelOf: (anchor: AnchorId) => FieldLabel;
  /** The words printed beside one button of a radio group. */
  readonly wordsBy: (w: WidgetPlace) => string | null;
  readonly placed: (anchor: AnchorId) => Placed;
  readonly labelLines: () => FormRead["labelLines"];
}

interface PageWork {
  readonly places: PagePlaces;
  /** The pieces outside every widget. */
  readonly all: readonly Piece[];
  readonly body: number;
  readonly widgets: ReadonlyMap<ObjRef, PlaceWidget>;
  /** Each widget's hint: the pieces inside its box. */
  readonly inside: ReadonlyMap<ObjRef, readonly Piece[]>;
}

const isButton = (k: FieldBase["kind"]): boolean => k === "checkbox" || k === "radio";

/** The widget a field's label is read for: its first that a person sees, else its first. */
const labelWidget = (b: FieldBase): WidgetPlace | undefined =>
  b.widgets.find((w) => w.model.visible === "yes") ?? b.widgets[0];

async function pageWork(
  engine: EngineDoc,
  page: PageModel,
  index: number,
  widgets: readonly { readonly ref: ObjRef; readonly rect: Rect; readonly button: boolean }[],
): Promise<PageWork> {
  const objects = index < engine.pageCount ? await engine.objects(index) : [];
  const boxes = objects
    .filter((o) => o.kind === "path" && (o.fill !== null || o.stroke !== null))
    .map((o) => o.rect);
  const text = await pageText(
    engine,
    page,
    index,
    widgets.map((w) => w.rect),
    boxes,
  );
  const byRef = new Map<ObjRef, PlaceWidget>(
    widgets.map((w) => [w.ref, { rect: w.rect, button: w.button }]),
  );
  return {
    places: new PagePlaces(text.pieces, [...byRef.values()], boxes, text.leaders),
    all: text.pieces,
    body: bodySizeOf(text.pieces),
    widgets: byRef,
    inside: new Map(widgets.map((w, i) => [w.ref, text.inside.get(i) ?? []])),
  };
}

type Hit = { readonly work: PageWork; readonly widget: PlaceWidget } | null;
interface Labelled {
  readonly label: FieldLabel;
  readonly pieces: readonly Piece[];
  readonly page: number | null;
}

/** The pages that hold widgets, each cut by them. A widget a flag hides still sits where it is drawn. */
async function pagesWork(
  engine: EngineDoc,
  pages: readonly PageModel[],
  bases: readonly FieldBase[],
): Promise<Map<number, PageWork>> {
  const onPage = new Map<number, { ref: ObjRef; rect: Rect; button: boolean }[]>();
  for (const b of bases)
    for (const w of b.widgets) {
      if (w.model.visible !== "yes" && w.model.visible !== "hidden_flag") continue;
      const here = { ref: w.model.ref, rect: w.model.rect, button: isButton(b.kind) };
      onPage.set(w.page, [...(onPage.get(w.page) ?? []), here]);
    }
  const work = new Map<number, PageWork>();
  for (const [i, ws] of onPage) {
    const page = pages[i];
    if (page !== undefined) work.set(i, await pageWork(engine, page, i, ws));
  }
  return work;
}

/**
 * Each widget's own words first, then each one's label from above, so no other widget reads them. A button's lead
 * read from the line above its row is every button's, and is not taken; a caption that hangs under another line is
 * that line's, and is not claimed from above.
 */
function claim(
  bases: readonly FieldBase[],
  work: ReadonlyMap<number, PageWork>,
  at: (w: WidgetPlace) => Hit,
): void {
  for (const b of bases)
    for (const w of b.widgets) {
      const hit = at(w);
      if (hit === null) continue;
      const places = hit.work.places;
      const button = isButton(b.kind);
      const own =
        b.kind === "radio" ? places.right(hit.widget) : ownWords(b.kind, places, hit.widget);
      for (const p of own?.pieces ?? [])
        if (!button || p.rect.bottom > hit.widget.rect.top) places.taken.add(p);
    }
  for (const pw of work.values())
    for (const w of pw.widgets.values()) {
      const above = pw.places.aboveOf(w);
      const near = above?.pieces.at(-1);
      if (above !== null && near !== undefined && captionOf(pw.places, near) === null)
        for (const p of above.pieces) pw.places.claimed.add(p);
    }
}

function labelOne(
  doc: ObjectDoc,
  b: FieldBase,
  tags: TagIndex | null,
  at: (w: WidgetPlace) => Hit,
): Labelled {
  const w = labelWidget(b);
  const hit = w === undefined ? null : at(w);
  const found = findLabel({
    // A radio field of one button, as hybrid forms make each box of a group, is read as the box a person sees.
    kind: b.kind === "radio" && b.widgets.length === 1 ? "checkbox" : b.kind,
    multiline: flagsOf(b.field).multiline,
    partial: b.field.fullName.split(".").at(-1) ?? b.field.fullName,
    tooltip: tooltipOf(doc, b.field.ref),
    tag: w === undefined || tags === null ? null : tags.labelOf(w.model.ref),
    widget: hit === null ? null : hit.widget,
    places: hit === null ? null : hit.work.places,
    inside: hit === null || w === undefined ? [] : (hit.work.inside.get(w.model.ref) ?? []),
  });
  return { ...found, page: w === undefined ? null : w.page };
}

interface PlacesInput {
  readonly doc: ObjectDoc;
  readonly engine: EngineDoc;
  readonly nodes: readonly PageNode[];
  readonly pages: readonly PageModel[];
  readonly bases: readonly FieldBase[];
}
type Chars = Awaited<ReturnType<EngineDoc["chars"]>>;

/**
 * The places found last over a page's characters: a file written with new values is read again over the reads of the
 * pages it left alone (read/reuse.ts), and its fields then stand among the same words.
 */
const found = new WeakMap<Chars, { readonly over: readonly Chars[]; readonly key: string; readonly places: Promise<FieldPlaces> }>();

/** Every field's label and section; those found before where the pages' words and all that is asked of them are the same. */
export async function formPlaces(input: PlacesInput): Promise<FieldPlaces> {
  const { doc, engine, bases, nodes } = input;
  const on = [...new Set(bases.flatMap((b) => b.widgets.map((w) => w.page)))].filter((i) => i >= 0 && i < engine.pageCount);
  const over = await Promise.all(on.map((i) => engine.chars(i)));
  const [first] = over;
  if (first === undefined) return placesFound(input);
  const key = JSON.stringify([
    nodes.length,
    bases.map((b) => [b.anchor, b.kind, b.field.fullName, b.field.flags, tooltipOf(doc, b.field.ref), b.widgets.map((w) => [w.page, w.model.ref, w.model.rect, w.model.visible])]),
  ]);
  const had = found.get(first);
  if (had !== undefined && had.key === key && had.over.length === over.length && had.over.every((c, i) => c === over[i])) return had.places;
  const places = placesFound(input);
  found.set(first, { over, key, places });
  return places;
}

async function placesFound(input: PlacesInput): Promise<FieldPlaces> {
  const { doc, engine, nodes, pages, bases } = input;
  const work = await pagesWork(engine, pages, bases);
  const at = (w: WidgetPlace): Hit => {
    const pw = work.get(w.page);
    const widget = pw?.widgets.get(w.model.ref);
    return pw === undefined || widget === undefined ? null : { work: pw, widget };
  };
  claim(bases, work, at);
  const tags = await readTags(doc, engine, nodes);
  const labels = new Map<AnchorId, Labelled>(
    bases.map((b) => [b.anchor, labelOne(doc, b, tags, at)]),
  );
  const used = new Map<number, Set<number>>();
  for (const l of labels.values())
    if (l.page !== null)
      for (const p of l.pieces) used.set(l.page, (used.get(l.page) ?? new Set()).add(p.line));
  const heads = new Map(
    [...work].map(([i, pw]) => [
      i,
      headingLines(
        pw.all,
        pw.body,
        used.get(i) ?? new Set(),
        [...pw.widgets.values()].map((x) => x.rect),
      ),
    ]),
  );
  const sectionOf = (b: FieldBase): SectionHead | null => {
    const w = labelWidget(b);
    if (w === undefined) return null;
    const tagged = tags?.sectionOf(w.model.ref) ?? null;
    if (tagged !== null)
      return {
        key: `tag ${tagged.id}`,
        title: shapeLabel(tagged.title),
        page: w.page,
        top: w.model.rect.top,
        from: "tag",
      };
    const h = nearestHeading(heads.get(w.page) ?? [], w.model.rect);
    if (h !== null)
      return {
        key: `p${w.page} l${h.line}`,
        title: shapeLabel(h.title),
        page: w.page,
        top: h.rect.top,
        from: "heading",
      };
    const pw = work.get(w.page);
    const boxed =
      pw === undefined
        ? null
        : boxHeading(
            pw.all,
            pw.places.boxes,
            [...pw.widgets.values()].map((x) => x.rect),
            used.get(w.page) ?? new Set(),
            w.model.rect,
          );
    return boxed === null
      ? null
      : {
          key: `p${w.page} l${boxed.line}`,
          title: shapeLabel(boxed.title),
          page: w.page,
          top: boxed.rect.top,
          from: "box",
        };
  };
  const byAnchor = new Map(bases.map((b) => [b.anchor, b]));
  return {
    labelOf: (a) =>
      labels.get(a)?.label ?? {
        text: null,
        source: "name",
        sure: false,
        alsoTooltip: null,
        hint: null,
      },
    wordsBy: (w) => {
      const hit = at(w);
      const right = hit === null ? null : hit.work.places.right(hit.widget);
      return right === null || wordsOf(right.text).length === 0 ? null : shapeLabel(right.text);
    },
    placed: (a) => {
      const b = byAnchor.get(a);
      const w = b === undefined ? undefined : labelWidget(b);
      return {
        anchor: a,
        at: w === undefined ? null : { page: w.page, rect: w.model.rect },
        section: b === undefined ? null : sectionOf(b),
      };
    },
    labelLines: () =>
      [...labels].flatMap(([field, l]) =>
        l.page === null
          ? []
          : [...new Set(l.pieces.map((p) => p.line))].map((line) => ({
              page: l.page as number,
              line,
              field,
            })),
      ),
  };
}
