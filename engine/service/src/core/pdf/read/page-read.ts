// One page as PDFium reads it: its characters into lines, its images, text kind, blankness and hidden text. Pages
// are read one at a time, in order, each in two calls to the engine, and a third that draws it where white words need
// it. Blocks wait for every page, since a document's body size and its running heads are read across pages.
import type { EngineDoc, PdfHiddenFact, PdfTextKind } from "@agentic-office/contracts";
import type { ObjRef, Rect } from "@agentic-office/types";
import type { ObjectDoc } from "../objects/index.ts";
import { fontNamed } from "./font-name.ts";
import { fontRefs } from "./fonts.ts";
import { lettersUnder, pictureUnder } from "./covers.ts";
import { darkBoxes, hasScan, pageTextFacts, pastEdge, textFacts, unseen, unseenWords } from "./hidden.ts";
import { marksOf } from "./marks.ts";
import type { LayerWords, ShownDoc } from "./layers-off.ts";
import { linesDrawnApart } from "./drawn-apart.ts";
import { drawnAgain, placedChars, type EngineChar, type LineInfo } from "./lines.ts";
import type { Drawn, PageAnswer, PageImage, PageMark, PageStamp, PastEdge, UnseenWords } from "./model.ts";
import { contentStreams, displaySize, type PageNode } from "./pages.ts";
import { showsShapes, withShown } from "./white.ts";
import { answersOf } from "../answer/read.ts";
import { stampsOf } from "../stamp/read.ts";
import { sectionsOf } from "../stamp/walk.ts";
import { storedOf, type Stored } from "./stored.ts";
import { coverOf, imagesOf, isBlank, isWhite, textKind } from "./text-kind.ts";

type PageObject = Awaited<ReturnType<EngineDoc["objects"]>>[number];

export interface PageRead {
  readonly node: PageNode;
  readonly chars: readonly EngineChar[];
  /** The stamps its content prints (core/pdf/stamp), whose characters its lines leave out. */
  readonly stamps: readonly PageStamp[];
  /** The answers ao wrote into its places (core/pdf/answer), whose characters its lines leave out. */
  readonly answers: readonly PageAnswer[];
  readonly objects: readonly PageObject[];
  readonly lines: readonly LineInfo[];
  /** The lines a person sees: no white on white, no invisible text but a scan's OCR layer. */
  readonly seen: readonly LineInfo[];
  readonly images: readonly PageImage[];
  readonly text: PdfTextKind;
  readonly blank: boolean;
  /** What its drawing takes in the file, for a page with no words; null for one with words. */
  readonly stored: Stored | null;
  readonly hidden: readonly PdfHiddenFact[];
  readonly unseen: readonly UnseenWords[];
  readonly pastEdge: readonly PastEdge[];
  readonly marks: readonly PageMark[];
  /** The words its switched-off layers hold, which none of the rest has. */
  readonly offLayers: readonly LayerWords[];
  /** The characters a later opaque fill or image hides, by index into `chars`. */
  readonly covered: ReadonlySet<number>;
  /** Those one hides in part. */
  readonly cut: ReadonlySet<number>;
  /** The black boxes the content draws. */
  readonly boxes: readonly { readonly rect: Rect; readonly picture: boolean }[];
  /** The printed rules: thin horizontal paths, which a form's rows are drawn with. */
  readonly rules: readonly Rect[];
  /** The shapes filled in a colour other than white, under half the page: bars and shaded boxes. */
  readonly fills: readonly Drawn[];
  /** The lines it draws: thin paths across or down, and each side of a wider stroked shape. */
  readonly strokes: readonly Drawn[];
  readonly fonts: ReadonlyMap<ObjRef, string>;
}

/** Whether a character's box lies within a stamp's, by its centre, give or take a point. */
const holds = (stamp: Rect, c: Rect): boolean => {
  const [x, y] = [(c.x0 + c.x1) / 2, (c.top + c.bottom) / 2];
  return x >= stamp.x0 - 1 && x <= stamp.x1 + 1 && y >= stamp.top - 1 && y <= stamp.bottom + 1;
};

/** Thinner than this, a path is a line; a table's grid lines are often separate paths 1 point thick. */
const THIN = 3;

/** The share of each side of a path's box that its lines draw to be a box: one with its corners cut is one. */
const WHOLE = 0.75;
/** The share of two sides across from each other that a box with round ends draws straight. */
const ROUND = 0.3;
/** The largest circle to tick, in points across. */
const CIRCLE = 16;

/**
 * Whether a stroked path draws a box, whole on its four sides or with its corners or ends round, or a small circle to
 * tick: strokes that meet at a point, an arc or a triangle close none. One whose outline is not read counts as one.
 */
function drawsBox({ rect: r, outline }: PageObject): boolean {
  if (outline === undefined) return true;
  const { top, right, bottom, left } = outline.sides;
  if (Math.min(top, right, bottom, left) >= WHOLE) return true;
  const small = Math.max(r.x1 - r.x0, r.bottom - r.top) <= CIRCLE;
  const round = Math.min(top, bottom) >= ROUND || Math.min(left, right) >= ROUND;
  return outline.closedCurve && (small || round);
}

/** A path's drawn lines, in the colour they are drawn: itself when it is thin, the four sides of its box when it
 * strokes a wider shape. A thick rule is one line, along its middle, in the space its ink takes. */
function strokesOf(o: PageObject): Drawn[] {
  const { x0, top, x1, bottom } = o.rect;
  const seen = (c: string | null): c is string => c !== null && !isWhite(c);
  if (o.kind !== "path" || !(seen(o.stroke) || seen(o.fill))) return [];
  if (Math.min(x1 - x0, bottom - top) < THIN) {
    const color = seen(o.stroke) ? o.stroke : (o.fill ?? "");
    return Math.max(x1 - x0, bottom - top) >= THIN ? [{ ...o.rect, color }] : [];
  }
  if (!seen(o.stroke)) return [];
  const h = 0.75;
  const line = o.outline?.line ?? null;
  if (line !== null) {
    const [x, y] = [(x0 + x1) / 2, (top + bottom) / 2];
    const middle =
      line === "across"
        ? { x0, top: y - h, x1, bottom: y + h }
        : { x0: x - h, top, x1: x + h, bottom };
    return [
      { ...o.rect, color: o.stroke, open: true },
      { ...middle, color: o.stroke },
    ];
  }
  const as = { color: o.stroke, ...(drawsBox(o) ? {} : { open: true as const }) };
  return [
    { x0, top: top - h, x1, bottom: top + h, ...as },
    { x0, top: bottom - h, x1, bottom: bottom + h, ...as },
    { x0: x0 - h, top, x1: x0 + h, bottom, ...as },
    { x0: x1 - h, top, x1: x1 + h, bottom, ...as },
  ];
}

export async function readPage(
  doc: ObjectDoc,
  engine: ShownDoc,
  node: PageNode,
  index: number,
): Promise<PageRead> {
  const { w, h } = displaySize(node);
  const inEngine = index < engine.pageCount;
  const chars = inEngine ? await engine.chars(index) : [];
  const objects = inEngine ? await engine.objects(index) : [];
  const fonts = fontRefs(doc, node.resources);
  // A stamp's characters are its line of notes.md, and an answer's are its place's value in fields.md, not the page's
  // own text: one printed or taken out leaves the page's lines, blocks, places and their anchors as they were. Their
  // indexes stay PDFium's.
  const streams = contentStreams(doc, node);
  const sections = sectionsOf(doc, streams, node.resources);
  const all = placedChars(chars, { w, h, rotate: node.rotate });
  const stamps = stampsOf(node, streams, sections).map((s): PageStamp => {
    const first = all.find((p) => p.c.artifact && holds(s.rect, p.c.rect));
    const font = first === undefined ? null : fontNamed(fonts, first.c.font);
    return { ...s, drawn: { font, bold: first?.bold ?? false, color: first?.c.color ?? "#000000" } };
  });
  const answers = answersOf(node, streams, sections);
  const ours = (c: EngineChar): boolean =>
    (c.artifact && stamps.some((s) => holds(s.rect, c.rect))) ||
    answers.some((a) => holds(a.ink, c.rect) && a.drawn.includes(c.ch));
  const placed = all.filter((p) => !ours(p.c));
  const page = await withShown({ page: index + 1, chars, objects, w, h }, engine);
  const { covered, cut } = await lettersUnder(page, engine);
  const facts = textFacts(page, covered);
  const again = drawnAgain(chars);
  const once = placed.filter((p) => covered.has(p.i) || !again(p.c));
  // Words typed anew over a box that hides the old ones stand at the old ones' height: each is a line of its own.
  const lines = linesDrawnApart(chars, once, fonts, (l) => l.chars.some((p) => covered.has(p.i)));
  const images = imagesOf(objects, w, h);
  const boxes = darkBoxes(page);
  const pictured = await pictureUnder(page, boxes, engine);
  const scan = hasScan(objects, w, h);
  return {
    node,
    chars,
    stamps,
    answers,
    objects,
    lines,
    seen: lines.filter((l) => !l.chars.every((p) => unseen(p, page, scan))),
    images,
    text: textKind(placed, scan),
    blank: isBlank(placed, objects, w, h) && !(await showsShapes(index, objects, engine)),
    stored: placed.length === 0 ? storedOf(doc, node) : null,
    hidden: pageTextFacts(page.page, facts),
    unseen: unseenWords(chars, facts),
    pastEdge: pastEdge(chars, w, h),
    marks: await marksOf(page, covered, engine),
    offLayers: inEngine ? ((await engine.offLayers?.(index)) ?? []) : [],
    covered,
    cut,
    boxes: boxes.map((rect, k) => ({ rect, picture: pictured[k] ?? false })),
    rules: objects
      .filter(
        (o) => o.kind === "path" && o.rect.bottom - o.rect.top < 2 && o.rect.x1 - o.rect.x0 >= 20,
      )
      .map((o) => o.rect),
    fills: objects
      .filter(
        (o) =>
          o.kind === "path" &&
          o.fill !== null &&
          !isWhite(o.fill) &&
          o.rect.x1 - o.rect.x0 >= 3 &&
          o.rect.bottom - o.rect.top >= 3 &&
          coverOf(o.rect, w, h) < 0.5,
      )
      .map((o) => ({ ...o.rect, color: o.fill ?? "" })),
    strokes: objects.flatMap(strokesOf),
    fonts,
  };
}
