// A page as a change of its words reads it: its content's glyphs matched to the characters PDFium reads, its blocks as
// its file prints them, its lines' boxes, what it draws and links; and a line of it with its changes laid out.
import type { EngineDoc } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import { arrayOf, nameOf, type ObjectDoc } from "../objects/index.ts";
import {
  at,
  boxOf,
  displaySize,
  toDisplay,
  type EngineChar,
  type PageModel,
  type PageNode,
  type PdfModel,
} from "../read/index.ts";
import type { PathDrawn } from "../content/path.ts";
import { IDENTITY, type Matrix, type Show } from "../content/walk.ts";
import { attachedTo, type Attached } from "./attached.ts";
import { drawnPage, glyphsOf, unitOf, type DrawnGlyph, type DrawnPage } from "./drawn.ts";
import { spanNow, type LaidLine, type LineSpace } from "./lay.ts";
import type { Letter, PrintedLine } from "./onlines.ts";
import { lineChars, printedBlocks, type PrintedBlock } from "./printed.ts";
import { along, type PageLines, type PageObject } from "./side.ts";

/** A path of the page where it stands now, in display space. */
export interface PathAt {
  readonly drawn: PathDrawn;
  readonly rect: Rect;
  /** What the change does to it, in display space. */
  readonly to: Matrix;
  /** One more of a path of the page, drawn after it. */
  readonly copy: boolean;
}
/** A part of the page, the whole paper wide, moved down: what stood from `level` to `end`. */
export interface Move {
  readonly level: number;
  readonly end: number;
  readonly by: number;
}

/** What a page's change is made from: the page as it is, or with parts of it moved down for new lines. */
export interface Page {
  readonly node: PageNode;
  readonly page: PageModel;
  readonly chars: readonly EngineChar[];
  readonly glyphs: readonly (readonly DrawnGlyph[])[];
  readonly blocks: readonly (PrintedBlock | null)[];
  readonly lines: PageLines;
  readonly objects: readonly PageObject[];
  readonly links: readonly Rect[];
  /** The boxes of its annotations but the fields', links among them. */
  readonly annots: readonly Rect[];
  readonly marks: DrawnPage["marks"];
  readonly paths: readonly PathAt[];
  /** In the order they were made. */
  readonly moves: readonly Move[];
  /** Where rules and boxes are drawn for new lines, or are gone from a part moved down as they stay. */
  readonly redrawn: readonly Rect[];
  /** How far each character of the parts moved stands under its place in the file, by PDFium's index. */
  readonly down: ReadonlyMap<number, number>;
}

/** A line of a page with its changes laid out. */
export interface LineChange {
  readonly line: PrintedLine;
  readonly laid: LaidLine;
  readonly space: LineSpace;
  readonly dir: 0 | 90 | 180 | 270;
}

/** Where letters stand along their line, by the glyphs that draw them. */
export function spaceOf(p: Page, letters: readonly Letter[], dir: LineChange["dir"]): LineSpace {
  const paper = displaySize(p.page);
  const at = (q: { x: number; y: number }): number =>
    along({ x0: q.x, x1: q.x, top: q.y, bottom: q.y }, dir, paper).from;
  const main = letters.map((l) => l.glyphs[0]);
  const zero = at({ x: 0, y: 0 });
  return {
    start: main.map((g) => (g === undefined ? 0 : at(g.from))),
    end: main.map((g) => (g === undefined ? 0 : at(g.to))),
    unit: (k) => {
      const show = main[k]?.show;
      return show === undefined ? 1 : at(unitOf(show, p.node)) - zero;
    },
  };
}

/** Whether a glyph's line runs at a slant to the page's sides, by more than a scan's skew. */
export function slanted(p: Page, g: DrawnGlyph): boolean {
  const u = unitOf(g.show, p.node);
  return Math.min(Math.abs(u.x), Math.abs(u.y)) > 0.02 * Math.max(Math.abs(u.x), Math.abs(u.y));
}

/** Letters drawn that no one sees. */
export const unseen = (s: Show): boolean => s.state.mode === 3 || s.state.mode === 7;

/** The least words may move or grow under a line drawn with them before the two are seen to part, in ems. */
const PARTED = 0.12;

/** What goes with some of the line's words and would no longer stand as they do; null when all still fits. */
export function partedFrom(p: Page, line: PrintedLine, laid: LaidLine, at: LineSpace): Attached["kind"] | null {
  const [l, box] = [p.page.lines[line.line], p.lines.at[line.line]];
  if (l === undefined || box === undefined) return null;
  const em = Math.max(1, ...line.letters.map((x) => x.c.size));
  for (const x of attachedTo(p.page, l.dir, box, em, p.objects, p.links)) {
    const on = line.letters.flatMap((_, k) => {
      const mid = ((at.start[k] ?? 0) + (at.end[k] ?? 0)) / 2;
      return mid > x.from && mid < x.to ? [k] : [];
    });
    const [a, b] = [on[0], on.at(-1)];
    if (a === undefined || b === undefined) continue;
    const now = spanNow(laid, at, a, b);
    const off = Math.max(Math.abs(now.from - (at.start[a] ?? 0)), Math.abs(now.to - (at.end[b] ?? 0)));
    if (off > PARTED * em) return x.kind;
  }
  return null;
}

/** The boxes of a page's annotations of the kinds that `are` has, in display space. */
function annotsOf(doc: ObjectDoc, node: PageNode, are: (kind: string | null) => boolean): Rect[] {
  return (arrayOf(at(doc, { t: "dict", v: node.dict }, "Annots")) ?? []).flatMap((v) => {
    const box = are(nameOf(at(doc, v, "Subtype"))) ? boxOf(doc, at(doc, v, "Rect")) : null;
    return box === null ? [] : [toDisplay(node, box)];
  });
}

/** Each line's box along it, from where its first letter starts to where its last one's advance ends. */
function lineBoxes(page: PageModel, chars: readonly EngineChar[], glyphs: Page["glyphs"]): PageLines {
  const paper = displaySize(page);
  return {
    page,
    at: page.lines.map((l) => {
      const box = along(l.rect, l.dir, paper);
      const list = lineChars(l, chars) ?? [];
      const [first, last] = [glyphs[list[0] ?? -1]?.[0], glyphs[list.at(-1) ?? -1]?.[0]];
      if (first === undefined || last === undefined) return box;
      const at = (q: { x: number; y: number }): number =>
        along({ x0: q.x, x1: q.x, top: q.y, bottom: q.y }, l.dir, paper).from;
      return { ...box, from: at(first.from), to: at(last.to) };
    }),
  };
}

/** The page `node` read for a change of its words; `engine` reads the file as it is. */
export async function readPage(
  doc: ObjectDoc,
  model: PdfModel,
  engine: EngineDoc,
  node: PageNode,
  index: number,
  plain = false,
): Promise<Page | null> {
  const page = model.pages[index];
  if (page === undefined) return null;
  const chars = await engine.chars(index);
  const drawn = drawnPage(doc, node);
  const glyphs = glyphsOf(chars, drawn.glyphs);
  return {
    node,
    page,
    chars,
    glyphs,
    blocks: printedBlocks(model, index, chars, plain),
    lines: lineBoxes(page, chars, glyphs),
    objects: await engine.objects(index),
    links: annotsOf(doc, node, (kind) => kind === "Link"),
    annots: annotsOf(doc, node, (kind) => kind !== "Widget"),
    marks: drawn.marks,
    paths: drawn.paths.map((d) => ({ drawn: d, rect: toDisplay(node, [...d.box]), to: IDENTITY, copy: false })),
    moves: [],
    redrawn: [],
    down: new Map(),
  };
}
