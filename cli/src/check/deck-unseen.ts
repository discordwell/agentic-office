// Words on a slide that nobody sees, in the colour they stand on or nearly, of a text box, a shape or a table's cell; the
// look a table takes of its style is counted, one PowerPoint knows by its id alone too. Only where every letter of them
// stands on one colour that is known, or a box's on one gradient whose colours are, near the words' own under nearly all
// of them: not over a picture or a drawing of another program, in WordArt, on marked words, nor where a click changes
// the piece.
import { some, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { backgroundIn } from "@agentic-office/service/ao/deck";
import { packagePart } from "@agentic-office/service/core";
import { contrast } from "@agentic-office/service/core/checks";
import { drawsAt } from "@agentic-office/service/core/fit";
import {
  drawColor,
  drawnFill,
  effectiveBody,
  effectiveRun,
  withBuiltInStyles,
  type ColorContext,
  type PieceModel,
  type TextAt,
  type TextBody,
} from "@agentic-office/service/core/pml";
import type { Box, Emu } from "@agentic-office/types";
import { groundsOf, inkOver, paintIn, type BehindCtx, type Paint } from "../deck/behind.ts";
import { colorsOf } from "../deck/departs.ts";
import { slideFit, type SlideFit } from "../deck/drawn.ts";
import { pixelsIn } from "../deck/image-parts.ts";
import { showsOn } from "./colours-apart.ts";
import type { DeckLook } from "./parts.ts";
import { quoted, slidesOf, type Spot } from "./said-once.ts";

/** Fewer letters than this are a mark. */
const LETTERS = 2;
/** The share of a gradient's points under the words, from which on where they do not show they are lost on it. */
const LOST = 0.8;
/** Where along a line its ground is looked at. */
const ALONG = [0.02, 0.25, 0.5, 0.75, 0.98];
/** What is drawn on a slide by another program, or by itself, whose colours are not known here. */
const OTHERS: ReadonlySet<PieceModel["kind"]> = new Set(["chart", "smartart", "ole", "media", "ink", "other", "table"]);
const FOOT: ReadonlySet<string> = new Set(["dt", "ftr", "sldNum"]);
/** A run whose letters are painted with more than a colour, or have one of their own behind them. */
const PAINTED = /<a:(?:highlight|gradFill|blipFill|pattFill|ln|effectLst|noFill)\b/u;

/** A link that keeps its words' own colour, where others are drawn in the theme's for links. */
const OWN_LINK = /\bhlinkClr\b[^>]*\bval="tx"/u;

interface Unseen extends Spot {
  readonly words: string;
  readonly ink: string;
  readonly on: string;
  readonly light: boolean;
  /** The box they stand in; null of a table's cell. */
  readonly box: Box | null;
}

/** What words stand on: as it is told, and at each point the colours it may have there. */
interface GroundOf extends Pick<Unseen, "on" | "light"> {
  readonly points: readonly (readonly string[])[];
}

interface OnSlide {
  readonly c: BehindCtx;
  readonly sf: SlideFit;
  readonly colors: ColorContext;
}

/** Whether a colour is lost at nearly all of the points, in every colour that each may have. */
const isLost = (ink: (on: string) => string, points: GroundOf["points"]): boolean => points.filter((p) => p.every((on) => !showsOn(ink(on), on))).length >= LOST * points.length;

/** The words of a body that do not show on their ground, with their own colour; none where any of them is painted. */
function hiddenOn({ c, sf, colors }: OnSlide, at: TextAt, body: TextBody, { points }: GroundOf): { readonly ink: string; readonly words: string }[] {
  const out = new Map<string, string>();
  body.paragraphs.forEach((p, n) => {
    for (const [ink, words] of out) out.set(ink, `${words} `);
    p.runs.forEach((r, j) => {
      if (r.kind !== "text" || r.text.trim() === "") return;
      const xml = c.xml(r.src.part).slice(r.src.from, r.src.to);
      if (PAINTED.test(xml)) return;
      const linked = r.props.link !== undefined && r.props.link !== null && !OWN_LINK.test(xml);
      const rgb = linked ? drawColor({ slot: "hlink", mods: [] }, colors).rgb : effectiveRun(c.deck, sf.slide, at, n, j).color.rgb;
      const over = (on: string): string => (linked ? rgb : inkOver(rgb, r.props.color, on));
      const ink = over(points[0]?.[0] ?? rgb);
      if (isLost(over, points)) out.set(ink, `${out.get(ink) ?? ""}${r.text}`);
    });
  });
  return [...out].map(([ink, words]) => ({ ink, words: words.replace(/\s+/gu, " ").trim() })).filter((x) => (x.words.match(/[\p{L}\p{N}]/gu) ?? []).length >= LETTERS);
}

const isLight = (rgb: string): boolean => contrast(rgb, "000000") > contrast(rgb, "FFFFFF");
const onColour = (on: string | null): GroundOf | null => (on === null ? null : { on, light: isLight(on), points: [[on]] });
const plain = (p: Paint): string | null => (p.from === null ? p.rgb : null);

/** Whether something under the piece at `at` covers a point in colours not known here. */
const veiled = ({ c, sf }: OnSlide, at: number, x: number, y: number): boolean =>
  sf.all.slice(0, at).some(([p, , e]) => {
    if (p.hidden || p.kind === "group" || x < p.box.x || x > p.box.x + p.box.w || y < p.box.y || y > p.box.y + p.box.h) return false;
    return OTHERS.has(p.kind) || p.alternate || e?.turned === true || /<a:grpFill\b|useBgFill="1"/u.test(c.xml(p.src.part).slice(p.src.from, p.src.to));
  });

/** Whether the slide, its layout or its master has a ground, or a shape filled with it, that is not read here. */
const unread = ({ c, sf }: OnSlide): boolean =>
  [sf.slide.part, sf.slide.layout, sf.slide.master].some((part) => backgroundIn(c.xml(part))?.kind === "other" || (part !== sf.slide.part && /\buseBgFill="1"/u.test(c.xml(part))));

/** The one colour or gradient that all lines of a piece's words stand on; null where they are several, or not known. */
function groundOf(o: OnSlide, at: number, own: Paint | null): GroundOf | null {
  const [p, , e] = o.sf.all[at] ?? [];
  if (p === undefined || e === undefined) return null;
  const paint = paintIn(o.c, o.sf, o.colors);
  const drawn = e.drawn();
  const found = new Set<string | null>();
  const points: (readonly string[])[] = [];
  for (const line of e.words)
    for (const share of ALONG) {
      const [x, y] = [line.x + line.w * share, line.y + line.h / 2];
      const inside = x >= e.box.x && x <= e.box.x + e.box.w && y >= e.box.y && y <= e.box.y + e.box.h && (drawn === null || drawsAt(drawn, x, y));
      const mine = own !== null && inside;
      if (!mine && veiled(o, at, x, y)) return null;
      const under = mine ? own : paint(at, { x: Math.round(x) as Emu, y: Math.round(y) as Emu, w: 0 as Emu, h: 0 as Emu }, null);
      found.add(under.at === undefined ? plain(under) : under.from);
      points.push(under.at?.(x, y) ?? []);
      if (found.size > 1) return null;
    }
  const [middle] = points[Math.floor(points.length / 2)] ?? [];
  return middle === undefined ? onColour([...found][0] ?? null) : { on: "a gradient of nearly that colour", light: isLight(middle), points };
}

/** Whether a body is no WordArt: "textNoShape" says so outright. */
const isPlain = (warp: string | null): boolean => warp === null || warp === "textNoShape";
const skipped = (p: PieceModel): boolean => p.hidden || p.alternate || FOOT.has(p.placeholder?.type ?? "");

/** The unseen words of the slide's boxes and shapes. */
function inBoxes(o: OnSlide): Omit<Unseen, "key" | "slide">[] {
  const grounds = groundsOf(o.c, o.sf, o.colors);
  return o.sf.all.flatMap(([p, path], at) => {
    const ground = grounds.get(p);
    if (ground === undefined || p.text === null || skipped(p) || !isPlain(effectiveBody(o.c.deck, o.sf.slide, p).warp)) return [];
    const on = groundOf(o, at, ground.own ? ground.on : null);
    return on === null ? [] : hiddenOn(o, { piece: path }, p.text, on).map((x) => ({ ...x, on: on.on, light: on.light, box: p.box }));
  });
}

/** The unseen words of the cells of the slide's tables. */
function inCells(o: OnSlide): Omit<Unseen, "key" | "slide">[] {
  const paint = paintIn(o.c, o.sf, o.colors);
  return o.sf.all.flatMap(([p, path], at) => {
    const { table } = p;
    if (table === null || skipped(p)) return [];
    const middle = (b: Box): boolean => veiled(o, at, b.x + b.w / 2, b.y + b.h / 2);
    return o.sf.fit.bodies.flatMap(({ cell, box, path: of }) => {
      const [r = 0, col = 0] = cell ?? [];
      const body = of.join() === path.join() && cell !== undefined ? table.rows[r]?.cells[col]?.text : undefined;
      const fill = body === undefined ? null : drawnFill(o.c.deck, table, r, col);
      if (body === undefined || fill === null || (typeof fill === "string" && fill !== "none") || (fill === "none" && middle(box))) return [];
      const on = onColour(plain(paint(at, box, fill === "none" ? null : fill)));
      return on === null ? [] : hiddenOn(o, { piece: path, cell: [r, col] }, body, on).map((x) => ({ ...x, on: on.on, light: on.light, box: null }));
    });
  });
}

function unseenIn({ doc, deck: held }: DeckRead): Unseen[] {
  const deck = withBuiltInStyles(held);
  const xml = (part: string): string => packagePart(doc, part)?.xml?.text ?? "";
  const c: BehindCtx = { deck, doc, xml, pixels: pixelsIn(doc) };
  return deck.slides.flatMap((s, i): Unseen[] => {
    const [sf, colors] = [slideFit(deck, i), colorsOf(deck, i)];
    if (sf === null || colors === null) return [];
    const changed = new Set((s.timing?.effects ?? []).flatMap((e) => e.targets.map((t) => t.spid)));
    const o: OnSlide = { c, sf, colors };
    if (unread(o) || sf.all.some(([p]) => changed.has(p.fileId))) return [];
    return [...inBoxes(o), ...inCells(o)].map((x) => ({ ...x, slide: i + 1, key: `unseen ${x.words}` }));
  });
}

const NAMES: Readonly<Record<string, string>> = { FFFFFF: "white", "000000": "black" };
const colour = (rgb: string): string => NAMES[rgb.toUpperCase()] ?? rgb;

/** Places nearer than this, 0.1 in, are one. */
const NEAR = 91_440;
const near = (a: Box, b: Box): boolean => Math.abs(a.x - b.x) < NEAR && Math.abs(a.y - b.y) < NEAR;
/** Whether words stood unseen before: the same, or others in the same colours at the same place or in a table. */
const stood = (a: Unseen, b: Unseen): boolean =>
  a.words === b.words || (a.ink === b.ink && a.on === b.on && (a.box === null || b.box === null ? a.box === b.box : near(a.box, b.box)));

function said(all: readonly Unseen[]): Finding[] {
  const [first] = all;
  if (first === undefined) return [];
  const { key, on, light, box } = first;
  const inks = [...new Set(all.map((x) => x.ink))];
  const other = light ? "dark" : "light";
  const words = some([...new Set(all.map((x) => quoted(x.words, 32)))]);
  return [
    {
      ...{ key, at: slidesOf(all), rank: 1 },
      seen: `the words ${words}${box === null ? " in a table" : ""} ${inks.every((ink) => ink === on) ? "cannot be seen" : "can hardly be read"}, ${some(inks.map(colour))} on ${colour(on)}`,
      fix: `Give them a ${other} colour${box === null ? `, or their cells a ${other} fill` : ""}`,
    },
  ];
}

/** One finding for each colour that words are lost on, of boxes and of tables apart. */
export function unseenWords({ was, now }: DeckLook): Finding[] {
  const found = unseenIn(now);
  const had = was === null || found.length === 0 ? [] : unseenIn(was);
  const anew = found.filter((x) => !had.some((o) => stood(x, o)));
  return [...Map.groupBy(anew, (x) => `${x.on} ${x.light} ${x.box === null}`).values()].flatMap(said);
}
