// One slide's fit and geometry: every text body laid out in its piece's frame with its autofit applied, each
// piece's extent on the slide, the overlap flags and the pieces off the slide. A text piece's extent is the area
// its lines cover; a picture's, chart's, table's or kept unit's is its whole box, and so is a shape's with a fill;
// a group's is the union of its members'. What it draws inside its extent, a wedge's outline or a turned box's, is
// worked out when asked. Its ink is its extent, or its whole box when it draws an outline, a line's or connector's own
// included. Paths are spTree paths; anchors are core/pieces'.
import type { FontMetricsSource } from "@agentic-office/contracts";
import { wholeEmu, type Box, type Emu } from "@agentic-office/types";
import type { DeckModel, PieceModel, SlideModel, TextBody } from "../pml/index.ts";
import { fitBody, type AutofitOutcome } from "./autofit.ts";
import { apply, frameOf, mapBox, type Frame } from "./geometry.ts";
import type { BodyLayout } from "./layout.ts";
import { cornersOf, filledOf, type Drawn } from "./outline.ts";
import {
  offSlide,
  overlaps,
  union,
  type OffSlide,
  type OverlapFlag,
  type PieceExtent,
} from "./overlap.ts";

export interface BodyFit {
  readonly path: readonly number[];
  /** A table cell's row and column; absent for the piece's own text. */
  readonly cell?: readonly [number, number];
  readonly layout: BodyLayout;
  readonly autofit: AutofitOutcome;
  /** The text's box on the slide: the piece's, grown where its autofit grew it, or the cell's. */
  readonly box: Box;
}
export interface SlideFit {
  readonly bodies: readonly BodyFit[];
  /** The top level, each group with its members. */
  readonly pieces: readonly PieceExtent[];
  readonly overlaps: readonly OverlapFlag[];
  readonly offSlide: readonly OffSlide[];
}

const KEPT: ReadonlySet<PieceModel["kind"]> = new Set([
  "picture",
  "table",
  "chart",
  "smartart",
  "media",
  "ole",
  "ink",
  "other",
]);

export function hasText(body: TextBody | null): boolean {
  return (
    body?.paragraphs.some((p) =>
      p.runs.some((r) => (r.kind === "text" || r.kind === "field") && r.text.trim() !== ""),
    ) ?? false
  );
}

function opaque(p: PieceModel): boolean {
  if (KEPT.has(p.kind)) return p.kept?.unfilled !== true;
  if (p.fill === "none") return false;
  return p.fill !== "inherited" || (p.style?.fill ?? null) !== null;
}

interface Walk {
  readonly deck: DeckModel;
  readonly slide: SlideModel;
  readonly fonts: FontMetricsSource;
  readonly bodies: BodyFit[];
}

/** The piece's own text in its frame: its body's fit, its box after autofit, and the lines' area on the slide. */
function ownText(w: Walk, path: readonly number[], p: PieceModel, frame: Frame) {
  if (p.text === null || p.boxFrom === "none") return null;
  const local: Box = { x: 0 as Emu, y: 0 as Emu, w: frame.w, h: frame.h };
  const f = fitBody(p.text, local, w.deck, w.slide, { piece: path }, w.fonts);
  const box = mapBox(frame.toSlide, f.box);
  w.bodies.push({ path, layout: f.layout, autofit: f.autofit, box });
  const c = f.layout.covered;
  const onSlide = (b: Box): Box =>
    mapBox(frame.toSlide, { ...b, x: wholeEmu(f.box.x + b.x), y: wholeEmu(f.box.y + b.y) });
  const lines = c === null || !hasText(p.text) ? null : { ...c, x: wholeEmu(f.box.x + c.x), y: wholeEmu(f.box.y + c.y) };
  const text = lines === null ? null : mapBox(frame.toSlide, lines);
  return { box, text, words: frame.turned ? [] : f.layout.words.map(onSlide), local: f.box, lines };
}

/** How far down a cell's words go, by its anchor, where its rows are `more` taller than the box it was laid out in. */
const lowered = (anchor: string | undefined, more: number): number =>
  anchor === "b" ? more : anchor === "ctr" ? more / 2 : 0;

/** How much higher than measured here PowerPoint may set a cell's words: by a sixth in the decks it saved itself. */
const HIGHER = 1.25;

/**
 * A table's cells, laid out in their columns; each row grows to its tallest cell, so the table grows with them, and a
 * cell's words stand by its anchor in the rows as they are drawn: grown, and all those it spans. PowerPoint keeps in the
 * frame the height it drew the table with and does not read it, so a program that lowers the rows leaves an old one:
 * the frame's height counts as far as the rows' words may reach.
 */
function tableText(w: Walk, path: readonly number[], p: PieceModel, frame: Frame) {
  const table = p.table;
  if (table === null) return null;
  const lefts = table.cols.map((_, i) => table.cols.slice(0, i).reduce((s, c) => s + c, 0));
  const heights: number[] = [];
  let reach = 0;
  const topOf = (r: number): number => heights.slice(0, r).reduce((s, h) => s + h, 0);
  const worded: { readonly r: number; readonly span: number; readonly at: Box; readonly anchor: string | undefined }[] = [];
  for (const [r, row] of table.rows.entries()) {
    const top = topOf(r);
    let tallest: number = row.h;
    let highest: number = row.h;
    for (const [c, cell] of row.cells.entries()) {
      if (cell.hMerge || cell.vMerge) continue;
      const width = table.cols.slice(c, c + cell.gridSpan).reduce((s, x) => s + x, 0);
      const local: Box = { x: wholeEmu(lefts[c] ?? 0), y: wholeEmu(top), w: wholeEmu(width), h: row.h };
      const f = fitBody(cell.text, local, w.deck, w.slide, { piece: path, cell: [r, c] }, w.fonts);
      w.bodies.push({
        path,
        cell: [r, c],
        layout: f.layout,
        autofit: f.autofit,
        box: mapBox(frame.toSlide, local),
      });
      highest = Math.max(highest, f.layout.status === "not_computed" ? frame.h : f.layout.needs * HIGHER);
      if (cell.rowSpan === 1 && f.layout.status !== "not_computed")
        tallest = Math.max(tallest, f.layout.needs);
      const words = union(f.layout.words) ?? f.layout.covered;
      if (words !== null && hasText(cell.text)) {
        const at = { ...words, x: wholeEmu(local.x + words.x), y: wholeEmu(top + words.y) };
        worded.push({ r, span: cell.rowSpan, at, anchor: f.layout.settings?.anchor });
      }
    }
    heights.push(tallest);
    reach += highest;
  }
  const texts = worded.map(({ r, span, at, anchor }) => {
    const more = topOf(r + span) - topOf(r) - (table.rows[r]?.h ?? 0);
    return mapBox(frame.toSlide, { ...at, y: wholeEmu(at.y + lowered(anchor, more)) });
  });
  const grownH = Math.max(topOf(heights.length), Math.min(frame.h, reach));
  const box = mapBox(frame.toSlide, {
    x: 0 as Emu,
    y: 0 as Emu,
    w: frame.w,
    h: wholeEmu(grownH),
  });
  return { box, text: union(texts), words: [], local: null, lines: null };
}

/** The share of its box a chart leaves bare along each side: its title, axes and slices stand inside of that. */
const BARE = 0.05;
const within = (b: Box, share: number): Box => ({
  x: wholeEmu(b.x + b.w * share),
  y: wholeEmu(b.y + b.h * share),
  w: wholeEmu(b.w * (1 - 2 * share)),
  h: wholeEmu(b.h * (1 - 2 * share)),
});

/**
 * What a piece draws where that is not its whole extent: the outline its geometry fills, the sides of a turned box, or a
 * chart with no ground of its own but for its bare margin; with the lines of its words, which can run past it. `local`: its box in its own space, after autofit.
 */
function drawnBy(p: PieceModel, frame: Frame, local: Box, lines: Box | null, solid: boolean): Drawn | null {
  const sides = (b: Box): Drawn => [[cornersOf(b).map((at) => apply(frame.toSlide, at))]];
  const words = lines === null ? [] : sides(lines);
  if (p.kept?.unfilled === true) return sides(within(local, BARE));
  if (!solid) return frame.turned ? words : null;
  const filled = filledOf(p, local, frame.toSlide) ?? (frame.turned ? sides(local) : null);
  return filled === null ? null : [...filled, ...words];
}

const once = <T>(of: () => T): (() => T) => {
  let had: { readonly value: T } | null = null;
  return () => (had ??= { value: of() }).value;
};

function extentOf(w: Walk, path: readonly number[], p: PieceModel): PieceExtent {
  const frame = frameOf(w.slide, path, p);
  const members = p.children.flatMap((c, i) => (c.hidden ? [] : [extentOf(w, [...path, i], c)]));
  const own = p.kind === "table" ? tableText(w, path, p, frame) : ownText(w, path, p, frame);
  const box = own?.box ?? p.box;
  const text =
    p.kind === "group"
      ? union(members.flatMap((m) => (m.text === null ? [] : [m.text])))
      : (own?.text ?? null);
  const solid = opaque(p);
  const whole: Box = own?.local ?? { x: 0 as Emu, y: 0 as Emu, w: frame.w, h: frame.h };
  const extent =
    p.kind === "group"
      ? union(members.flatMap((m) => (m.extent === null ? [] : [m.extent])))
      : p.kind === "connector" || p.boxFrom === "none"
        ? null
        : KEPT.has(p.kind) || solid
          ? box
          : text;
  // An outline is ink a band reads but no extent: a frame drawn round a text box is no overlap.
  const ink =
    p.kind === "group"
      ? union(members.flatMap((m) => (m.ink === null ? [] : [m.ink])))
      : p.outline && p.boxFrom !== "none"
        ? box
        : extent;
  return {
    path,
    box,
    extent,
    drawn: once(() => (p.kind === "group" ? null : drawnBy(p, frame, whole, own?.lines ?? null, solid))),
    ink,
    text,
    words: p.kind === "group" ? [] : (own?.words ?? []),
    content: KEPT.has(p.kind),
    opaque: solid || members.some((m) => m.opaque),
    backdrop: p.kind === "picture" || p.kind === "shape",
    emptyPlaceholder: p.placeholder !== null && p.kind === "text" && !hasText(p.text),
    turned: frame.turned,
    members,
  };
}

/** The slide's fit: computed in process, with no render. */
export function fitSlide(deck: DeckModel, slide: SlideModel, fonts: FontMetricsSource): SlideFit {
  const w: Walk = { deck, slide, fonts, bodies: [] };
  const pieces = slide.pieces.flatMap((p, i) => (p.hidden ? [] : [extentOf(w, [i], p)]));
  const size = { cx: deck.size.cx, cy: deck.size.cy };
  return {
    bodies: w.bodies,
    pieces,
    overlaps: overlaps(pieces, size),
    offSlide: offSlide(pieces, size),
  };
}
