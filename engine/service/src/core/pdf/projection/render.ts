// pdf_render: at most four pages a call, each a PNG from PDFium with the core's marks drawn over it, 1,000 pixels on
// its long side by default, and the call for the pages after the fourth; `fields` crops to those fields, the lines
// their label finder read and their neighbours at the page's own scale, so a crop costs a share of a page's image
// tokens. Tokens are width times height over 750, the API's rule for an image under its size cap (inference from the
// vision documentation, not counted by the API here).
import type {
  EngineDoc,
  PdfRenderInput,
  PdfRenderOutput,
  PdfRefusal,
  PdfViewSwitches,
} from "@agentic-office/contracts";
import { parsePages, type DraftRev, type Rect } from "@agentic-office/types";
import type { PageModel, PdfModel } from "../read/index.ts";
import { viewName } from "./fields.ts";
import { drawMarks } from "./marks.ts";
import { blockBoxes, pageHeight } from "./pages.ts";
import { decodePng, encodePng } from "./png.ts";
import { spansText } from "./spans.ts";

export interface PdfRenderContext {
  readonly doc: string;
  readonly draft: DraftRev;
  readonly arm: PdfViewSwitches;
  /** The long side of a picture a person asked for, which no cap on a model's images holds; else the input's width. */
  readonly longSide?: number | undefined;
}
export type PdfRenderResult =
  | { readonly ok: true; readonly output: PdfRenderOutput }
  | { readonly ok: false; readonly refusal: Extract<PdfRefusal, { code: "page_not_found" }> };

export const RENDER_LONG_SIDE = 1000;
export const RENDER_PAGES = 4;
/** How far a crop reaches past the named fields, to show the words printed by them (inferred). */
const NEIGHBOURS = { x: 144, y: 36 } as const;

export const imageTokens = (w: number, h: number): number => Math.round((w * h) / 750);

function pageWidth(p: PageModel): number {
  const [x0, y0, x1, y1] = p.boxes.crop;
  return p.rotate % 180 === 0 ? Math.abs(x1 - x0) : Math.abs(y1 - y0);
}

const union = (rs: readonly Rect[]): Rect => ({
  x0: Math.min(...rs.map((r) => r.x0)),
  top: Math.min(...rs.map((r) => r.top)),
  x1: Math.max(...rs.map((r) => r.x1)),
  bottom: Math.max(...rs.map((r) => r.bottom)),
});
const meets = (a: Rect, b: Rect): boolean =>
  a.x0 < b.x1 && b.x0 < a.x1 && a.top < b.bottom && b.top < a.bottom;

type Mark = PdfRenderOutput["pages"][number]["marks"][number];

function marksOf(
  model: PdfModel,
  index: number,
  mode: PdfRenderInput["marks"],
  arm: PdfViewSwitches,
): Mark[] {
  const page = model.pages[index];
  if (page === undefined) return [];
  // A file with no fields has the places its pages print for answers outlined as its fields.
  if (mode === "fields")
    return [
      ...(model.form?.fields ?? []).flatMap((f) =>
        f.widgets
          .filter((w) => w.page === page.key && w.visible === "yes")
          .map((w) => ({
            anchor: f.anchor,
            kind: "field" as const,
            rect: w.rect,
            name: viewName(f, arm),
          })),
      ),
      ...page.places.map((p) => ({
        anchor: p.anchor,
        kind: "field" as const,
        rect: p.rect,
        name: p.label,
      })),
    ];
  if (mode === "notes")
    return model.notes
      .filter((n) => n.page === page.key)
      .map((n) => ({ anchor: n.anchor, kind: "note" as const, rect: n.rect, name: n.author }));
  if (mode === "blocks")
    return blockBoxes(model, index, arm).map((b) => ({
      anchor: b.anchor,
      kind: "block" as const,
      rect: b.rect,
      name: b.kind.replace("_", " "),
    }));
  return [];
}

/** The fonts a page's text draws with that the file does not embed, which a viewer draws with a substitute. */
function substituted(model: PdfModel, page: PageModel): string[] {
  const refs = new Set(
    page.lines.flatMap((l) => l.spans.flatMap((s) => (s.font === null ? [] : [s.font]))),
  );
  return [...refs].flatMap((r) => {
    const f = model.fonts.get(r);
    return f === undefined || f.embedded || f.type === "standard14" ? [] : [f.baseFont];
  });
}

async function renderOne(
  engine: EngineDoc,
  model: PdfModel,
  index: number,
  input: PdfRenderInput,
  { arm, longSide: asked }: PdfRenderContext,
): Promise<PdfRenderOutput["pages"][number]> {
  const page = model.pages[index];
  if (page === undefined) throw new Error(`no page ${index + 1}`);
  const [w, h] = [pageWidth(page), pageHeight(page)];
  const longSide = asked ?? input.width ?? RENDER_LONG_SIDE;
  const named = new Set<string>(input.fields ?? []);
  // The label's own lines join the crop, since the finder reads them up to 200 pt off, past the neighbours.
  const labels = page.labelLines.flatMap((l) =>
    l.fields.some((a) => named.has(a)) ? (page.lines[l.line]?.rect ?? []) : [],
  );
  const widgets = (model.form?.fields ?? []).flatMap((f) =>
    named.has(f.anchor) ? f.widgets.filter((x) => x.page === page.key).map((x) => x.rect) : [],
  );
  const boxes = widgets.length === 0 ? [] : [...widgets, ...labels];
  const crop =
    boxes.length === 0
      ? null
      : (() => {
          const u = union(boxes);
          return {
            x0: Math.max(0, u.x0 - NEIGHBOURS.x),
            top: Math.max(0, u.top - NEIGHBOURS.y),
            x1: Math.min(w, u.x1 + NEIGHBOURS.x),
            bottom: Math.min(h, u.bottom + NEIGHBOURS.y),
          };
        })();
  const clip = crop ?? { x0: 0, top: 0, x1: w, bottom: h };
  // A crop keeps the page's scale: its long side is the page's long side's share of the pixels.
  const px = Math.max(
    200,
    Math.round((longSide * Math.max(clip.x1 - clip.x0, clip.bottom - clip.top)) / Math.max(w, h)),
  );
  const png = await engine.render(index, { longSidePx: px, clip: crop, withForms: true });
  const pixels = decodePng(png);
  const mode = input.marks ?? (page.widgets.length > 0 ? "fields" : "none");
  const marks = marksOf(model, index, mode, arm).filter((m) => meets(m.rect, clip));
  const scale = px / Math.max(clip.x1 - clip.x0, clip.bottom - clip.top, 1);
  drawMarks(pixels, { clip, scale }, marks);
  return {
    page: index + 1,
    png: marks.length === 0 ? png : encodePng(pixels),
    px: { w: pixels.width, h: pixels.height },
    imageTokens: imageTokens(pixels.width, pixels.height),
    marks,
    substituted: substituted(model, page),
  };
}

export async function renderPdfPages(
  engine: EngineDoc,
  model: PdfModel,
  input: PdfRenderInput,
  ctx: PdfRenderContext,
): Promise<PdfRenderResult> {
  const n = model.pages.length;
  const parsed = parsePages(input.pages, n);
  if (!parsed.ok)
    return {
      ok: false,
      refusal: {
        code: "page_not_found",
        given: parsed.given,
        pages: n,
        didYouMean: parsed.didYouMean,
      },
    };
  const all = Array.from({ length: n }, (_, i) => i + 1);
  const asked = [...new Set(parsed.spans.flatMap((s) => all.slice(s.first - 1, s.last)))].sort(
    (a, b) => a - b,
  );
  const rest = asked.slice(RENDER_PAGES);
  const out: PdfRenderOutput["pages"][number][] = [];
  for (const p of asked.slice(0, RENDER_PAGES))
    out.push(await renderOne(engine, model, p - 1, input, ctx));
  const next = rest.length === 0 ? null : { ...input, pages: spansText(rest) };
  return { ok: true, output: { doc: ctx.doc, draft: ctx.draft, pages: out, next } };
}
