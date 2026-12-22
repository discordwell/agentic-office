// doc.render through the session: the named document's current draft drawn by the host's converter and PDFium, read
// by its format (FormatLook), beside the version the turn opened, drawn and read the same way: its page count, and
// whether each note was there (render-turn.ts). It runs in the kernel's queue, so a session converts one file at a
// time; the host's converter keeps the last conversions, so a second look at an unchanged draft, or at the opened
// version, converts nothing (render/cache.ts). It stores nothing.
import {
  RENDER_IMAGES,
  RENDER_LONG_SIDE_PX,
  RenderInputSchema,
  type DocSessionDeps,
  type RefusalReason,
  type Refused,
} from "@agentic-office/contracts";
import type {
  LayoutNote,
  RenderAsk,
  RenderDrawn,
  RenderOutput,
  RenderRefusal,
} from "@agentic-office/contracts/render";
import type { CallId } from "@agentic-office/types";
import { openDrawing, type Drawing, type DrawnPng } from "../render/draw.ts";
import type { DrawnPage, PagesRead } from "../render/facts.ts";
import { draftOf, resolveDoc } from "./kernel/docs.ts";
import { parseInput, type FieldTable } from "./kernel/input.ts";
import { refuse } from "./kernel/refuse.ts";
import type { Draft, KernelState, Parts } from "./kernel/state.ts";
import { pagesAsked } from "./render-input.ts";
import { markTurn, type Seen } from "./render-turn.ts";

/** The draft's conversion, then the base's, within the socket's 25 s (kernel/tools TIMEOUTS). */
const DRAFT_MS = 13_000;
const BASE_MS = 8_000;
/** The most pages the legend lists when none is asked. */
const LEGEND_MAX = 30;

export interface FormatLook<X extends Parts> {
  readonly unit: "page" | "slide";
  /** The anchor as the draft holds it, or why it names no block. */
  anchor(
    doc: Draft<X>,
    text: string,
  ):
    | { readonly ok: true; readonly anchor: string }
    | { readonly ok: false; readonly reason: RefusalReason };
  read(doc: Draft<X>, pages: readonly DrawnPage[], deps: DocSessionDeps): PagesRead;
  /** The bytes the converter draws in place of the saved file's, for a format LibreOffice misdraws as saved. */
  readonly drawn?: (state: X["state"]) => Uint8Array;
  /** Whether the file holds no page at all, as a deck with no slide, which LibreOffice draws as one. */
  readonly bare?: (state: X["state"]) => boolean;
}

const TOOL = "doc.render";

/** A bare number for `pages` is read as its text. */
function withPagesText(raw: unknown): unknown {
  if (typeof raw !== "object" || raw === null || !("pages" in raw)) return raw;
  const pages = raw.pages;
  return typeof pages === "number" ? { ...raw, pages: String(pages) } : raw;
}

function countNote(
  unit: string,
  count: number,
  before: { readonly count: number | null; readonly failed: RenderRefusal | null },
  made: boolean,
  hidden: PagesRead["hidden"],
): LayoutNote {
  const units = (n: number): string => `${n} ${n === 1 ? unit : `${unit}s`}`;
  const now = hidden?.drawn === true ? `${units(count)}, ${hidden.count} hidden` : units(count);
  const versus = made
    ? "; the file is new this turn"
    : before.count === null
      ? `; the count before this turn is not known: ${before.failed?.code.replaceAll("_", " ") ?? "not drawn"}`
      : before.count === count
        ? ", as before this turn"
        : `; it was ${before.count} before this turn`;
  const left =
    hidden === null || hidden.drawn
      ? ""
      : `; ${units(hidden.count)} more ${hidden.count === 1 ? "is" : "are"} hidden and not drawn`;
  return { kind: "page_count", page: null, text: `${now}${versus}${left}` };
}

/** The version the turn opened, as drawn: its page count, and its notes and legend read as the draft's are; the
 * draft's own when the turn changed nothing. */
interface Opened {
  readonly count: number | null;
  readonly failed: RenderRefusal | null;
  readonly seen: Seen | null;
}

async function openedOf<X extends Parts>(
  s: KernelState<X>,
  doc: Draft<X>,
  drawing: Drawing,
  read: PagesRead,
  look: FormatLook<X>,
): Promise<Opened> {
  if (doc.state === doc.base) return { count: drawing.pageCount, failed: null, seen: read };
  if (look.bare?.(doc.base) === true) return { count: 0, failed: null, seen: null };
  const converter = s.deps.converter;
  if (converter === undefined) return { count: null, failed: null, seen: null };
  const base = await openDrawing(
    { bytes: look.drawn?.(doc.base) ?? doc.core.save(doc.base), name: doc.name },
    { converter, engine: s.deps.pdfium },
    BASE_MS,
  );
  if (!base.ok) return { count: null, failed: base.refusal, seen: null };
  try {
    const seen = look.read({ ...doc, state: doc.base }, base.value.pages, s.deps);
    return { count: base.value.pageCount, failed: null, seen };
  } finally {
    base.value.close();
  }
}

/** The pages the images show: those asked, else the pages the notes name and then the last, at most four. */
function imagePages(
  asked: readonly number[] | null,
  notes: readonly LayoutNote[],
  count: number,
): number[] {
  if (asked !== null) return [...asked];
  const noted = notes.flatMap((n) => (n.page === null ? [] : [n.page]));
  return [...new Set([...noted, count])]
    .filter((p) => p >= 1)
    .slice(0, RENDER_IMAGES)
    .sort((a, b) => a - b);
}

function notDrawn<X extends Parts>(
  doc: Draft<X>,
  unit: RenderOutput["unit"],
  refusal: RenderRefusal,
): RenderDrawn {
  return {
    output: {
      doc: doc.name,
      draft: doc.draft,
      unit,
      pageCount: 0,
      before: null,
      legend: [],
      unlisted: 0,
      notes: [],
      images: [],
      noImages: null,
      failed: refusal,
    },
    pngs: [],
  };
}

const outOfRange = (pages: readonly number[], count: number, unit: string): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: "pages",
      problem: `${unit} ${pages.join(", ")} asked`,
      expected: `${unit}s 1 to ${count}: the draft has ${count}`,
      didYouMean: null,
    },
  ],
});

/** The call parsed and checked against the draft: its document, the pages it asks, and its anchors. */
interface Asked<X extends Parts> {
  readonly doc: Draft<X>;
  readonly pages: readonly number[] | null;
  readonly anchors: readonly string[];
  /** The input as sent, which a refusal's corrected call starts from. */
  readonly original: Readonly<Record<string, unknown>>;
}

async function askedOf<X extends Parts>(
  s: KernelState<X>,
  raw: unknown,
  call: CallId,
  look: FormatLook<X>,
  table: FieldTable | undefined,
): Promise<Asked<X> | Refused> {
  const original =
    typeof raw === "object" && raw !== null ? (raw as Readonly<Record<string, unknown>>) : {};
  s.calls.set(call, { seq: ++s.seq, tool: TOOL, file: null, key: null });
  const parsed = parseInput(TOOL, RenderInputSchema, withPagesText(raw), table);
  if (!parsed.ok)
    return refuse(s, null, call, TOOL, { code: "invalid_input", issues: parsed.issues }, original);
  const r = await resolveDoc(s, parsed.value.doc);
  if (!r.ok) return refuse(s, null, call, TOOL, r.reason, original);
  const doc =
    (s.closed === null ? undefined : s.docs.get(r.file)) ?? (await draftOf(s, r.file, r.name));
  const named = parsed.value.anchors ?? [];
  const pages = pagesAsked(parsed.value.pages, named);
  if (!pages.ok) return refuse(s, doc, call, TOOL, pages.reason, original);
  const anchors: string[] = [];
  for (const text of named) {
    const a = look.anchor(doc, text);
    if (!a.ok) return refuse(s, doc, call, TOOL, a.reason, original);
    anchors.push(a.anchor);
  }
  return { doc, pages: pages.value, anchors, original };
}

/** The output of a drawing: the count before, the legend of the pages asked or all, the notes and the images. */
async function drawnOutput<X extends Parts>(
  s: KernelState<X>,
  a: Asked<X>,
  drawing: Drawing,
  ask: RenderAsk,
  look: FormatLook<X>,
): Promise<RenderDrawn> {
  const { doc } = a;
  const count = drawing.pageCount;
  const read = look.read(doc, drawing.pages, s.deps);
  const made = s.made.has(doc.file);
  const before = made
    ? { count: null, failed: null, seen: null }
    : await openedOf(s, doc, drawing, read, look);
  const byAnchor = [...new Set(a.anchors.map((x) => read.pageOf(x)))].sort((x, y) => x - y);
  const asked = a.pages ?? (a.anchors.length > 0 ? byAnchor : null);
  const listed = asked ?? read.legend.slice(0, LEGEND_MAX).map((p) => p.page);
  const pngs: DrawnPng[] = [];
  if (ask.images)
    for (const p of imagePages(asked, read.notes, count))
      pngs.push(await drawing.image(p, RENDER_LONG_SIDE_PX));
  const output: RenderOutput = {
    doc: doc.name,
    draft: doc.draft,
    unit: look.unit,
    pageCount: count,
    before: before.count,
    legend: read.legend.filter((p) => listed.includes(p.page)),
    unlisted: asked === null ? Math.max(0, count - LEGEND_MAX) : 0,
    notes: [countNote(look.unit, count, before, made, read.hidden), ...markTurn(read, before.seen)],
    images: pngs.map((p) => ({ page: p.page, width: p.width, height: p.height })),
    noImages: ask.images ? null : "text_only",
    failed: null,
  };
  return { output, pngs: pngs.map((p) => ({ page: p.page, png: p.png })) };
}

export async function renderOf<X extends Parts>(
  s: KernelState<X>,
  raw: unknown,
  call: CallId,
  ask: RenderAsk,
  look: FormatLook<X>,
  table?: FieldTable,
): Promise<RenderDrawn | Refused> {
  const a = await askedOf(s, raw, call, look, table);
  if ("outcome" in a) return a;
  const converter = s.deps.converter;
  if (converter === undefined)
    return notDrawn(a.doc, look.unit, {
      code: "unreachable",
      detail: "this host has no converter",
    });
  const opened = await openDrawing(
    { bytes: look.drawn?.(a.doc.state) ?? a.doc.core.save(a.doc.state), name: a.doc.name },
    { converter, engine: s.deps.pdfium },
    DRAFT_MS,
  );
  if (!opened.ok) return notDrawn(a.doc, look.unit, opened.refusal);
  const drawing = opened.value;
  try {
    const past = (a.pages ?? []).filter((p) => p > drawing.pageCount);
    if (past.length === 0) return await drawnOutput(s, a, drawing, ask, look);
    const reason = outOfRange(past, drawing.pageCount, look.unit);
    return await refuse(s, a.doc, call, TOOL, reason, a.original);
  } finally {
    drawing.close();
  }
}
