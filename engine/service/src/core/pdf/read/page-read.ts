// One page as PDFium reads it: its characters into lines, its images, text kind, blankness and hidden text. Pages
// are read one at a time, in order, each in two calls to the engine. Blocks wait for every page, since a document's
// body size and its running heads are read across pages.
import type { EngineDoc, PdfHiddenFact, PdfTextKind } from "@agentic-office/contracts";
import type { ObjRef, Rect } from "@agentic-office/types";
import type { ObjectDoc } from "../objects/index.ts";
import { fontRefs } from "./fonts.ts";
import { coveredChars, darkBoxes, hasScan, pageTextFacts, unseen } from "./hidden.ts";
import { linesOf, placedChars, type EngineChar, type LineInfo } from "./lines.ts";
import type { PageImage } from "./model.ts";
import { displaySize, type PageNode } from "./pages.ts";
import { coverOf, imagesOf, isBlank, isWhite, textKind } from "./text-kind.ts";

type PageObject = Awaited<ReturnType<EngineDoc["objects"]>>[number];

export interface PageRead {
  readonly node: PageNode;
  readonly chars: readonly EngineChar[];
  readonly objects: readonly PageObject[];
  readonly lines: readonly LineInfo[];
  /** The lines a person sees: no white on white, no invisible text but a scan's OCR layer. */
  readonly seen: readonly LineInfo[];
  readonly images: readonly PageImage[];
  readonly text: PdfTextKind;
  readonly blank: boolean;
  readonly hidden: readonly PdfHiddenFact[];
  /** The characters a later opaque fill or image hides, by index into `chars`. */
  readonly covered: ReadonlySet<number>;
  /** The black boxes the content draws. */
  readonly boxes: readonly Rect[];
  /** The printed rules: thin horizontal paths, which a form's rows are drawn with. */
  readonly rules: readonly Rect[];
  /** The shapes filled in a colour other than white, under half the page: bars and shaded boxes. */
  readonly fills: readonly Rect[];
  /** The lines it draws: thin paths across or down, and each side of a wider stroked shape. */
  readonly strokes: readonly Rect[];
  readonly fonts: ReadonlyMap<ObjRef, string>;
}

/** Thinner than this, a path is a line; a table's grid lines are often separate paths 1 point thick. */
const THIN = 3;

/** A path's drawn lines: itself when it is thin, the four sides of its box when it strokes a wider shape. */
function strokesOf(o: PageObject): Rect[] {
  const { x0, top, x1, bottom } = o.rect;
  const seen = (c: string | null): boolean => c !== null && !isWhite(c);
  if (o.kind !== "path" || !(seen(o.stroke) || seen(o.fill))) return [];
  if (Math.min(x1 - x0, bottom - top) < THIN)
    return Math.max(x1 - x0, bottom - top) >= THIN ? [o.rect] : [];
  if (!seen(o.stroke)) return [];
  const h = 0.75;
  return [
    { x0, top: top - h, x1, bottom: top + h },
    { x0, top: bottom - h, x1, bottom: bottom + h },
    { x0: x0 - h, top, x1: x0 + h, bottom },
    { x0: x1 - h, top, x1: x1 + h, bottom },
  ];
}

export async function readPage(
  doc: ObjectDoc,
  engine: EngineDoc,
  node: PageNode,
  index: number,
): Promise<PageRead> {
  const { w, h } = displaySize(node);
  const inEngine = index < engine.pageCount;
  const chars = inEngine ? await engine.chars(index) : [];
  const objects = inEngine ? await engine.objects(index) : [];
  const fonts = fontRefs(doc, node.resources);
  const placed = placedChars(chars, { w, h, rotate: node.rotate });
  const lines = linesOf(chars, placed, fonts);
  const images = imagesOf(objects, w, h);
  const scan = hasScan(objects, w, h);
  return {
    node,
    chars,
    objects,
    lines,
    seen: lines.filter((l) => !l.chars.every((p) => unseen(p, objects, scan))),
    images,
    text: textKind(placed, images),
    blank: isBlank(placed, objects, w, h),
    hidden: pageTextFacts({ page: index + 1, chars, objects, w, h }),
    covered: coveredChars({ page: index + 1, chars, objects, w, h }),
    boxes: darkBoxes({ page: index + 1, chars, objects, w, h }),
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
      .map((o) => o.rect),
    strokes: objects.flatMap(strokesOf),
    fonts,
  };
}
