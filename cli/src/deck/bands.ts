// The bands of a slide's content area that hold no ink, each a third of the area's height or more: above, below or
// between its pieces. Ink is the fit's own measure of a piece (PieceExtent.ink): the area its lines cover, or the whole
// box of a picture, chart, table, or shape with a fill or an outline, a line's included. The content area is the
// layout's content placeholders, else the area under its title down to its footers; a cover, a section slide and a
// layout with neither have none; nor has a slide whose content stands near the middle of its area, as placed there. A
// save names them on the slides it added or whose pieces it added, removed, moved, sized or filled, each with the form
// that would fill it (fill-form.ts).
import type { Box, Emu } from "@agentic-office/types";
import { union, type PieceExtent } from "@agentic-office/service/core/fit";
import {
  layoutOf,
  masterMatch,
  masterOf,
  type DeckModel,
  type MasterModel,
  type PlaceholderModel,
  type SlideModel,
} from "@agentic-office/service/core/pml";
import { parseSlide, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { sameBox } from "./change.ts";
import type { SlideFit } from "./drawn.ts";
import { contentOf, formFor, sidesForm, writeOver } from "./fill-form.ts";
import { knownOf, type DeckBase, type Layout } from "./folder.ts";
import { byAnchor } from "./refits.ts";

const CONTENT: ReadonlySet<string> = new Set([
  "obj",
  "tbl",
  "chart",
  "dgm",
  "media",
  "clipArt",
  "pic",
]);
const TITLE: ReadonlySet<string> = new Set(["title"]);
const FOOTERS: ReadonlySet<string> = new Set(["dt", "ftr", "sldNum", "hdr"]);
const inch = (emu: number): string => (emu / 914_400).toFixed(2);

/** The boxes of the placeholders of these types: each its own, else its master's. */
function placesOf(
  phs: readonly PlaceholderModel[],
  master: MasterModel | null,
  types: ReadonlySet<string>,
): Box[] {
  return phs.flatMap((p) => {
    if (!types.has(p.type)) return [];
    const box = p.box ?? (master === null ? null : (masterMatch(master, p.type)?.box ?? null));
    return box === null ? [] : [box];
  });
}

/** The slide's content area; null on a cover, a section slide, or a layout with no content placeholder or title. */
function contentArea(deck: DeckModel, slide: SlideModel): Box | null {
  const layout = layoutOf(deck, slide);
  if (layout === null || layout.type === "title" || layout.type === "secHead") return null;
  if (slide.pieces.some((p) => p.placeholder?.type === "ctrTitle")) return null;
  const master = masterOf(deck, slide);
  const content = union(placesOf(layout.placeholders, master, CONTENT));
  if (content !== null) return content;
  const title = placesOf(layout.placeholders, master, TITLE)[0];
  if (title === undefined) return null;
  const top = title.y + title.h;
  const own = placesOf(layout.placeholders, master, FOOTERS);
  const feet = own.length > 0 ? own : placesOf(master?.placeholders ?? [], null, FOOTERS);
  const bottom = Math.min(deck.size.cy, ...feet.filter((b) => b.y >= top).map((b) => b.y));
  return bottom > top ? { x: title.x, y: top as Emu, w: title.w, h: (bottom - top) as Emu } : null;
}

/** Each piece's ink by the fit's measure, a group's member by member. */
const inksOf = (es: readonly PieceExtent[]): Box[] =>
  es.flatMap((e) => (e.members.length > 0 ? inksOf(e.members) : e.ink === null ? [] : [e.ink]));

/** Whether a span meets another: a level line, of no length, where it lies within it (fit's intersect drops one). */
const meets = (at: number, length: number, from: number, span: number): boolean =>
  length === 0 ? at >= from && at <= from + span : at < from + span && at + length > from;

/** The slide's content area and the spans down it its pieces' ink covers, in order; null where it has no such area. */
function inkSpans(
  deck: DeckModel,
  sf: SlideFit,
): { readonly area: Box; readonly spans: (readonly [number, number])[] } | null {
  const area = contentArea(deck, sf.slide);
  if (area === null) return null;
  const [top, bottom] = [area.y, area.y + area.h];
  const spans = inksOf(sf.fit.pieces)
    .flatMap((b) =>
      meets(b.x, b.w, area.x, area.w) && meets(b.y, b.h, top, area.h)
        ? [[Math.max(b.y, top), Math.min(b.y + b.h, bottom)] as const]
        : [],
    )
    .sort((a, b) => a[0] - b[0]);
  return { area, spans };
}

/** The share of its content area's height the slide's ink covers; null where it has no content area. */
export function inkShare(deck: DeckModel, sf: SlideFit): number | null {
  const ink = inkSpans(deck, sf);
  if (ink === null || ink.area.h <= 0) return null;
  let [at, covered] = [ink.area.y as number, 0];
  for (const [y0, y1] of ink.spans) {
    covered += Math.max(0, y1 - Math.max(at, y0));
    at = Math.max(at, y1);
  }
  return covered / ink.area.h;
}

/** The slide's bands with no ink in its content area, as a receipt says them; null when it has none. */
export function emptyBands(deck: DeckModel, sf: SlideFit): string | null {
  const ink = inkSpans(deck, sf);
  if (ink === null) return null;
  const { area, spans } = ink;
  const [top, bottom] = [area.y, area.y + area.h];
  if (spans.length === 0)
    return `no ink in its content area (y ${inch(top)} to ${inch(bottom)} in, ${inch(area.h)} in high)`;
  const gaps: Gap[] = [];
  let at: number = top;
  for (const [y0, y1] of spans) {
    if (y0 > at) gaps.push([at === top ? "above" : "between", at, y0]);
    at = Math.max(at, y1);
  }
  if (bottom > at) gaps.push(["below", at, bottom]);
  const named = gaps.filter(([, from, to]) => 3 * (to - from) >= area.h);
  if (named.length === 0 || inMiddle(gaps, named)) return null;
  const said = named.map(
    ([where, from, to]) =>
      `${inch(to - from)} in with no ink ${where} its pieces (y ${inch(from)} to ${inch(to)} in)`,
  );
  return `${said.join("; ")}, of its content area's ${inch(area.h)} in height`;
}

type Gap = readonly [where: string, from: number, to: number];

/** Of the room over and under content that stands near the middle of its area, the less is at least this share of the more. */
const NEAR_MIDDLE = 0.6;

/** Whether the content stands near the middle of its area, as placed there, and not at its top or foot. */
function inMiddle(gaps: readonly Gap[], named: readonly Gap[]): boolean {
  const room = (where: string): number =>
    gaps.filter(([at]) => at === where).reduce((n, [, from, to]) => n + to - from, 0);
  const [over, under] = [room("above"), room("below")];
  return named.every(([at]) => at !== "between") && Math.min(over, under) >= NEAR_MIDDLE * Math.max(over, under);
}

const holds = (p: PieceNode): boolean =>
  p.text !== null || p.paras.length > 0 || p.rows.length > 0 || p.chart !== null;

/** Whether the save added the slide, or added, removed, moved, sized or filled a piece of it. */
function reshaped(base: DeckBase, disk: Layout, anchor: string, file: string): boolean {
  const was = base.slides.find((x) => x.anchor === anchor);
  if (was === undefined) return true;
  const before = byAnchor(base.files[was.file] ?? "", base);
  const after = byAnchor(disk.files.get(file)?.text ?? "", disk.base);
  if (before.size !== after.size) return true;
  return [...after].some(([a, p]) => {
    const b = before.get(a);
    if (b === undefined) return true;
    const moved = b.box !== null && p.box !== null && !sameBox(b.box, p.box);
    return moved || (!holds(b) && holds(p));
  });
}

/** A slide's line in a receipt, with the slide's anchor. */
export interface SlideSaid {
  readonly anchor: string;
  readonly line: string;
}

/** A title that names a list of what the talk holds. */
const AGENDA = /^(?:agenda|contents|outline|overview|topics|today|(?:what|where) we(?:'ll| will| are going)\b.*)$/iu;
/** The most lines the starter's closing slide holds at its size. */
const ASKS = 4;

/** The deck's own layout for a list on the plain one, as a new deck has them, by its title or its place at the end. */
function ownLayout(disk: Layout, file: string, doc: SlideDoc, own: PieceNode): string | null {
  if (doc.head?.layout !== "Title and Content" || own.paras.length < 2) return null;
  const title = doc.pieces.find((p) => p.label.startsWith("title"));
  const words = (title?.text ?? title?.paras[0]?.text ?? "").trim();
  const last = disk.base.slides.at(-1)?.file === file && own.paras.length <= ASKS;
  const name = AGENDA.test(words) ? "Agenda" : last ? "Closing" : null;
  return name !== null && name in disk.base.layouts ? name : null;
}

/** What fills the slide in this file, after its bands; nothing where its words name no form. */
function filledBy(disk: Layout, file: string): string {
  const doc = parseSlide(disk.files.get(file)?.text ?? "", knownOf(disk.base), disk.base.layouts);
  const own = contentOf(doc.pieces);
  const [left, right] = ["left", "right"].map((name) => doc.pieces.find((p) => p.label === name));
  if (own === null && left !== undefined && right?.line === left.last + 1) {
    const sides = sidesForm(left, right);
    return sides === null ? "" : `. Filled by ${sides.what}: ${writeOver({ line: left.line, last: right.last }, sides)}`;
  }
  if (own === null) return "";
  const layout = ownLayout(disk, file, doc, own);
  if (layout !== null)
    return `. Its own layout fills it, the title down the left and these lines beside it: on its line 1 write \`layout "${layout}"\``;
  const form = formFor(own);
  return form === null ? "" : `. Filled by ${form.what}: ${writeOver(own, form)}`;
}

/** The receipt's lines: each band on a slide the save changed that it added or whose pieces it reshaped. */
export function bandLines(base: DeckBase, disk: Layout, touched: ReadonlySet<string>): SlideSaid[] {
  return disk.base.slides.flatMap((s) => {
    const band = disk.bands.get(s.anchor);
    if (band === undefined || !touched.has(s.anchor)) return [];
    return reshaped(base, disk, s.anchor, s.file)
      ? [{ anchor: s.anchor, line: `- ${s.file}: ${band}${filledBy(disk, s.file)}` }]
      : [];
  });
}

/** A ⚑ line on a slide's empty lower part: where its content ends, or the room under it (contracts deck-view words). */
const LOWER =
  /^- \S+ line \d+ .*?: ⚑ (?:content ends |text .*\(\d+\.\d\d in free under the content\))/u;

/**
 * Each empty space named once, with one thing to do: a slide's band line names its space, so its ⚑ lines on its empty
 * lower part are left out of `flags`. `lower`: the slides whose empty lower part the receipt names, by anchor, whose
 * drawing's note on it is left out too.
 */
export function spaceOnce(
  flags: readonly SlideSaid[],
  bands: readonly SlideSaid[],
): { readonly flags: SlideSaid[]; readonly lower: ReadonlySet<string> } {
  const banded = new Set(bands.map((b) => b.anchor));
  const kept = flags.filter((f) => !(banded.has(f.anchor) && LOWER.test(f.line)));
  const flagged = kept.filter((f) => LOWER.test(f.line)).map((f) => f.anchor);
  return { flags: kept, lower: new Set([...banded, ...flagged]) };
}
