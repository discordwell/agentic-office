// The bands of a slide's content area that hold no ink, each a third of the area's height or more: above, below or
// between its pieces. Ink is the fit's own measure of a piece (PieceExtent.ink): the area its lines cover, or the whole
// box of a picture, chart, table, or shape with a fill or an outline, a line's included. The content area is the
// layout's content placeholders, else the area under its title down to its footers; a cover, a section slide and a
// layout with neither have none; nor has a slide whose content stands near the middle of its area, as placed there. A
// save names them on the slides it added, and on those whose pieces it changed and which it left emptier or empty at
// another place, each with the form that would fill it (fill-form.ts).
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
import type { TableAt } from "./table-form.ts";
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

/** Where a slide's ink stands down its content area, and what a receipt says of the bands with none; null for none. */
export interface Filled {
  readonly said: string | null;
  /** The area's top and foot, then the top and foot of each stretch of it that holds ink, in order, none meeting another. */
  readonly ink: readonly number[];
}

/** Null where the slide has no content area. */
export function filledOf(deck: DeckModel, sf: SlideFit): Filled | null {
  const ink = inkSpans(deck, sf);
  if (ink === null) return null;
  const joined: number[] = [];
  for (const [from, to] of ink.spans) {
    const foot = joined.at(-1);
    if (foot !== undefined && from <= foot) joined[joined.length - 1] = Math.max(foot, to);
    else joined.push(from, to);
  }
  return { said: emptyBands(ink), ink: [ink.area.y, ink.area.y + ink.area.h, ...joined] };
}

/** The bands with no ink in a content area, as a receipt says them; null when it has none. */
function emptyBands({ area, spans }: NonNullable<ReturnType<typeof inkSpans>>): string | null {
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

/** A slide lost ink once it covers this much less of its area than before, a share of the area's height. */
const LESS = 0.02;
/** A slide's ink moved once this much of what it covered is bare, a share of the area's height. */
const BARED = 0.1;

/**
 * Whether a slide's content area is emptier than before the save, or empty at another place: a piece moved a little
 * leaves a slide someone else made as full as it was. True for a slide the folder's base says nothing of, a new one.
 */
function emptier(was: readonly number[] | undefined, now: readonly number[], less = LESS): boolean {
  const [top = 0, foot = 0, ...old] = was ?? [];
  if (was === undefined || foot <= top) return true;
  const pairs = (xs: readonly number[]): (readonly [number, number])[] =>
    xs.flatMap((x, i) => (i % 2 === 0 ? [[x, xs[i + 1] ?? x] as const] : []));
  const [before, after] = [pairs(old), pairs(now.slice(2))];
  const length = (xs: readonly (readonly [number, number])[]): number => xs.reduce((n, [a, b]) => n + b - a, 0);
  const both = before.flatMap(([a, b]) => after.map(([c, d]) => Math.max(0, Math.min(b, d) - Math.max(a, c))));
  const kept = both.reduce((n, x) => n + x, 0);
  const share = (n: number): number => n / (foot - top);
  return share(length(before) - length(after)) > less || share(length(before) - kept) > BARED;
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

/** Where a slide's one piece stands: its line, the foot of the slide's content area, whose ink this is, and the title. */
export const standsAt = (text: string, doc: SlideDoc, own: PieceNode, ink: readonly number[]): TableAt => {
  const title = doc.pieces.find((p) => p.label.startsWith("title"));
  return {
    line: text.split("\n")[own.line - 1] ?? "",
    foot: (ink[1] ?? 0) / 914_400,
    title: title?.text ?? title?.paras.map((q) => q.text).join(" ") ?? "",
  };
};

/** What fills the slide in this file, whose ink stands so, after its bands; nothing where its words name no form. */
function filledBy(disk: Layout, file: string, ink: readonly number[]): string {
  const text = disk.files.get(file)?.text ?? "";
  const doc = parseSlide(text, knownOf(disk.base), disk.base.layouts);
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
  const form = formFor(own, standsAt(text, doc, own, ink));
  return form === null ? "" : `. Filled by ${form.what}: ${writeOver(own, form)}`;
}

/** Where each slide's ink stood before the save, by its anchor; undefined for a slide the save made. */
export type InkBefore = (slide: string) => readonly number[] | undefined;

/** What a save says of the empty space on its slides. */
export interface Bands {
  /** Each band on a slide the save added, or whose pieces it reshaped and left emptier. */
  readonly said: readonly SlideSaid[];
  /** The slides whose pieces it reshaped and left as full as they were: their empty space is their author's, by anchor. */
  readonly asFull: ReadonlySet<string>;
  /** Those, and the slides whose words alone it changed, a line fewer at most: no drawing's note names their lower part. */
  readonly stood: ReadonlySet<string>;
}

/** Whether a slide's content is lines of words alone, in one place or in two side by side. */
function isListed(disk: Layout, file: string): boolean {
  const { pieces } = parseSlide(disk.files.get(file)?.text ?? "", knownOf(disk.base), disk.base.layouts);
  const [left, right] = ["left", "right"].map((name) => pieces.find((p) => p.label === name));
  return [contentOf(pieces), left !== undefined && right !== undefined ? left : null].some((p) => p !== null && p.paras.length > 0 && p.rows.length === 0 && p.chart === null);
}
/** Lists of a deck that stand so before a new one that does is as its author has them, and how much emptier it may be. */
const [AS_THEIRS, NO_MORE] = [2, 0.05];
/** The largest share of its content area's height that a slide leaves bare in one stretch. */
function barest([top = 0, foot = 0, ...ink]: readonly number[]): number {
  const ends = [top, ...ink, foot];
  return foot <= top ? 0 : Math.max(...ends.flatMap((y, k) => (k % 2 === 0 ? [(ends[k + 1] ?? y) - y] : []))) / (foot - top);
}

/** `opened`: whether a piece, by its anchor, stood in the deck at ao open. */
export function bandLines(base: DeckBase, disk: Layout, touched: ReadonlySet<string>, before: InkBefore, opened: (piece: string) => boolean = () => false): Bands {
  const [asFull, stood] = [new Set<string>(), new Set<string>()];
  const theirs = disk.base.slides
    .filter((s) => !touched.has(s.anchor) && disk.bands.get(s.anchor)?.said != null && [...byAnchor(disk.files.get(s.file)?.text ?? "", disk.base).keys()].some(opened) && isListed(disk, s.file))
    .map((s) => barest(disk.bands.get(s.anchor)?.ink ?? []));
  const usual = theirs.length < AS_THEIRS ? 0 : Math.max(...theirs) + NO_MORE;
  const said = disk.base.slides.flatMap((s) => {
    if (!touched.has(s.anchor)) return [];
    const band = disk.bands.get(s.anchor);
    const shaped = reshaped(base, disk, s.anchor, s.file);
    const less = band === undefined ? shaped : emptier(before(s.anchor), band.ink, shaped ? LESS : BARED);
    if (!less) stood.add(s.anchor);
    if (!shaped || band === undefined || band.said === null) return [];
    const isUsual = before(s.anchor) === undefined && band.ink.length > 2 && barest(band.ink) <= usual && isListed(disk, s.file);
    if (less && !isUsual) return [{ anchor: s.anchor, line: `- ${s.file}: ${band.said}${filledBy(disk, s.file, band.ink)}` }];
    asFull.add(s.anchor);
    return [];
  });
  return { said, asFull, stood };
}

/** A ⚑ line on a slide's empty lower part: where its content ends, or the room under it (contracts deck-view words). */
const LOWER =
  /^- \S+ line \d+ .*?: ⚑ (?:content ends |text .*\(\d+\.\d\d in free under the content\))/u;

/**
 * Each empty space named once, with one thing to do: a slide's band line names its space, so its ⚑ lines on its empty
 * lower part are left out of `flags`, as are those of a slide the save left as full as it was. `lower`: the slides whose
 * empty lower part the receipt names, or leaves to its author, by anchor, whose drawing's note on it is left out.
 */
export function spaceOnce(
  flags: readonly SlideSaid[],
  { said, asFull, stood }: Bands,
): { readonly flags: SlideSaid[]; readonly lower: ReadonlySet<string> } {
  const banded = new Set([...said.map((b) => b.anchor), ...asFull]);
  const kept = flags.filter((f) => !(banded.has(f.anchor) && LOWER.test(f.line)));
  const flagged = kept.filter((f) => LOWER.test(f.line)).map((f) => f.anchor);
  return { flags: kept, lower: new Set([...banded, ...stood, ...flagged]) };
}
