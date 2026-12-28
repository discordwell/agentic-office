// What a text piece's words are drawn in, and on: the words' colours as the slide draws them, and what is drawn behind
// the words' middle: the piece's own fill, else the nearest piece below it on the slide that draws there, else the
// layout's or master's drawing there, else the slide's, layout's or master's background. A PNG or JPEG picture is read
// as its mean colour under the words, given after its name; any other picture or a gradient is named, its colour not
// read. So a contrast check needs neither the slide's XML nor a sample of its drawing. Words drawn in nearly the
// colour of a fill or background behind them get a ⚑ that names the theme colour that shows there; a sample of a
// picture gets none.
import type { ColorValue, OpenDocument } from "@agentic-office/contracts";
import type { Box, Emu, PartName } from "@agentic-office/types";
import { relationshipsOf } from "@agentic-office/service/core";
import { contrast } from "@agentic-office/service/core/checks";
import { backgroundIn } from "@agentic-office/service/ao/deck";
import {
  blended,
  bodyRun,
  coverOf,
  drawColor,
  effectiveRun,
  layoutOf,
  masterOf,
  matchPlaceholder,
  writtenColor,
  type ColorContext,
  type DeckModel,
  type ParagraphModel,
  type PieceModel,
  type SlideModel,
} from "@agentic-office/service/core/pml";
import { drawsAt, filledOf, ownAffine, union, type Drawn } from "@agentic-office/service/core/fit";
import type { SlideFit } from "./drawn.ts";
import { backgroundAt, shapeAt, type ColoursAt } from "./gradient-at.ts";
import type { MeanColour, Share } from "./ink.ts";

export interface BehindCtx {
  readonly deck: DeckModel;
  readonly doc: OpenDocument;
  readonly xml: (part: string) => string;
  /** An image part's mean colour over a region, decoded once; null for one that cannot be read. */
  readonly pixels: (part: string) => MeanColour | null;
}

/**
 * What is behind words: a colour, with what it was sampled from; or only what is there, its colour not read. `name`:
 * the theme colour a piece's own fill is set by, which its line names.
 */
export interface Paint {
  readonly rgb: string | null;
  readonly from: string | null;
  readonly name?: string;
  /** The slide draws it, by a piece or its own background, where its layout or master does not. */
  readonly here?: boolean;
  /** How much of what is behind it shows not, 0 to 1, for a fill a person sees through; absent for the whole. */
  readonly cover?: number;
  /** The colours of a gradient at a point of the slide, where it reads; its `rgb` is null all the same. */
  readonly at?: ColoursAt;
}
const withAt = (at: ColoursAt | null): Pick<Paint, "at"> => (at === null ? {} : { at });

const WHITE: Paint = { rgb: "FFFFFF", from: null };

/** The region of `area` inside `frame`, as shares of the frame, through a picture's crop and flips. */
export function shareOf(area: Box, frame: Box, p: PieceModel | null): Share {
  const f = (v: number, lo: number, n: number): number => Math.min(1, Math.max(0, (v - lo) / n));
  let [x0, x1] = [f(area.x, frame.x, frame.w), f(area.x + area.w, frame.x, frame.w)];
  let [y0, y1] = [f(area.y, frame.y, frame.h), f(area.y + area.h, frame.y, frame.h)];
  if (p?.flipH === true) [x0, x1] = [1 - x1, 1 - x0];
  if (p?.flipV === true) [y0, y1] = [1 - y1, 1 - y0];
  return cropped({ x0, x1, y0, y1 }, p);
}

/** A share of a picture's unflipped frame as a share of its image, through its crop. */
export function cropped(s: Share, p: PieceModel | null): Share {
  const crop = p?.picture?.crop ?? { l: 0, t: 0, r: 0, b: 0 };
  const along = (v: number, lo: number, hi: number): number =>
    lo / 100_000 + v * (1 - (lo + hi) / 100_000);
  return {
    x0: along(s.x0, crop.l, crop.r),
    x1: along(s.x1, crop.l, crop.r),
    y0: along(s.y0, crop.t, crop.b),
    y1: along(s.y1, crop.t, crop.b),
  };
}

/**
 * An image part sampled over a share of it, said as from `what`; null where most of that share is see-through, so what
 * is below shows; its colour not read where the image cannot be read.
 */
function sampled(c: BehindCtx, media: string | null, share: Share, what: string): Paint | null {
  const mean = media === null ? null : c.pixels(media);
  if (mean === null) return { rgb: null, from: what };
  const m = mean(share);
  return m === null || m.cover < 0.5 ? null : { rgb: m.rgb, from: what };
}

/** The fill a slide's piece draws: its own, else its style's, else that of its layout's or master's placeholder. */
function fillOf(c: BehindCtx, s: OnParts, q: PieceModel): PieceModel["fill"] {
  const own = q.fill === "inherited" ? (q.style?.fill ?? q.fill) : q.fill;
  if (own !== "inherited" || q.placeholder === null) return own;
  const { layout, master } = matchPlaceholder(layoutOf(c.deck, s), masterOf(c.deck, s), q.placeholder);
  const given = layout?.fill ?? "inherited";
  return given === "inherited" ? (master?.fill ?? given) : given;
}

/** What piece q of slide `s`, framed at `box` on it, draws under `area`; null where it lets what is below show. */
function paintOf(
  c: BehindCtx,
  s: OnParts,
  q: PieceModel,
  box: Box,
  area: Box,
  colors: ColorContext,
  whose: string,
): Paint | null {
  if (q.kind === "picture")
    return sampled(
      c,
      q.picture?.media ?? null,
      shareOf(area, box, q),
      PICTURE_OF[whose] ?? "a picture",
    );
  const fill = fillOf(c, s, q);
  if (fill === "inherited" || fill === "none") return null;
  if (fill === "gradient") return { rgb: null, from: `${whose} gradient`, ...withAt(shapeAt(c.xml(q.src.part), q, box, colors)) };
  if (fill === "picture" || fill === "pattern")
    return { rgb: null, from: `${whose} ${fill === "picture" ? "picture fill" : fill}` };
  const cover = coverOf(fill);
  if (cover < 1) return { rgb: drawColor(fill, colors).rgb, from: null, cover };
  // The piece's own fill set by a theme colour's name reads as that name, as a save writes it.
  const named = whose === "its own" && q.fill !== "inherited" ? nameOf(fill) : null;
  const rgb = drawColor(fill, colors).rgb;
  return named === null ? { rgb, from: null } : { rgb, from: null, name: named };
}

/** A picture by what draws it; a slide line's own facts name "the master's picture" for the ink its words are near. */
const PICTURE_OF: Readonly<Record<string, string>> = {
  "the slide's": "a picture on the slide",
  "the layout's": "a picture the layout draws",
  "the master's": "a picture the master draws",
};

const holds = (b: Box, x: number, y: number): boolean =>
  x >= b.x && x <= b.x + b.w && y >= b.y && y <= b.y + b.h;

/** The background a part declares, or null when it declares none. */
function backgroundOf(
  c: BehindCtx,
  part: PartName,
  area: Box,
  colors: ColorContext,
  whose: string,
  theme: PartName | null,
): Paint | null {
  const bg = backgroundIn(c.xml(part));
  if (bg === null || bg.kind === "other") return null;
  if (bg.kind === "picture") {
    const media = relationshipsOf(c.doc, part).find((r) => r.id === bg.rel)?.part ?? null;
    const [{ cx, cy }, { l, t, r, b }] = [c.deck.size, bg.past];
    const drawn = { x: -l * cx, y: -t * cy, w: (1 + l + r) * cx, h: (1 + t + b) * cy } as Box;
    return sampled(c, media, shareOf(area, drawn, null), `${whose} background picture`);
  }
  if (bg.kind === "colour") return { rgb: drawColor(bg.color, colors).rgb, from: null };
  const whole = { x: 0, y: 0, w: c.deck.size.cx, h: c.deck.size.cy } as Box;
  return { rgb: null, from: `${whose} background gradient`, ...withAt(backgroundAt(c.xml(part), theme === null ? "" : c.xml(theme), whole, colors)) };
}

/** A paint over what is behind it, as a person sees the two: itself, where it covers the whole. */
function seenOver(top: Paint, below: Paint): Paint {
  const [{ rgb, cover }, { at, ...rest }] = [top, below];
  if (cover === undefined || rgb === null) return top;
  const here = top.here === true || below.here === true;
  if (below.rgb === null) return { ...rest, here, ...(at && { at: (x, y) => at(x, y).map((c) => blended(rgb, cover, c)) }) };
  return { rgb: blended(rgb, cover, below.rgb), from: below.from, here };
}

/**
 * A piece drawn on the slide with its frame there, a member's its group's child space mapped, and what it draws of it
 * where that is not all, as a circle or a wheel's wedge.
 */
type Framed = readonly [PieceModel, Box, () => Drawn | null];

/** A layout's or master's shape, framed. */
const framed = (q: PieceModel): Framed => {
  const at = q.xfrm;
  const own = (): Drawn | null =>
    at === null ? null : filledOf(q, { x: 0 as Emu, y: 0 as Emu, w: at.cx, h: at.cy }, ownAffine(at));
  return [q, q.box, own];
};

/** Whether a piece draws at a point. */
function isAt([, box, own]: Framed, x: number, y: number): boolean {
  if (!holds(box, x, y)) return false;
  const drawn = own();
  return drawn === null || drawsAt(drawn, x, y);
}

/** A slide by its parts, or a layout as a slide of it that draws nothing. */
type OnParts = Pick<SlideModel, "part" | "layout" | "master" | "showMasterShapes">;

/** What slide `s` draws behind `area` under the piece at `at` of the slide's pieces in drawing order. */
export function under(
  c: BehindCtx,
  s: OnParts,
  all: readonly Framed[],
  at: number,
  area: Box,
  colors: ColorContext,
): Paint {
  const [x, y] = [area.x + area.w / 2, area.y + area.h / 2];
  const [layout, master] = [layoutOf(c.deck, s), masterOf(c.deck, s)];
  const above = (ps: readonly PieceModel[]): Framed[] => [...ps].reverse().map(framed);
  const drawn: [readonly Framed[], string][] = [[all.slice(0, at).reverse(), "the slide's"]];
  if (s.showMasterShapes) drawn.push([above(layout?.shapes ?? []), "the layout's"]);
  if (s.showMasterShapes && layout?.showMasterShapes !== false)
    drawn.push([above(master?.shapes ?? []), "the master's"]);
  // What a person sees through is kept, front to back, until something behind it covers the whole.
  const veils: Paint[] = [];
  const through = (last: Paint): Paint => veils.reduceRight((below, v) => seenOver(v, below), last);
  for (const [pieces, whose] of drawn)
    for (const piece of pieces) {
      const [q, box] = piece;
      // A layout's or master's placeholder draws on no slide; a slide's own may be filled.
      const prompt = q.placeholder !== null && whose !== "the slide's";
      if (q.hidden || q.kind === "group" || prompt || !isAt(piece, x, y)) continue;
      const paint = paintOf(c, s, q, box, area, colors, whose);
      if (paint === null) continue;
      const seen = { ...paint, here: whose === "the slide's" };
      if (paint.cover === undefined) return through(seen);
      veils.push(seen);
    }
  for (const [part, whose] of [
    [s.part, "the slide's"],
    [s.layout, "the layout's"],
    [s.master, "the master's"],
  ] as const) {
    const paint = backgroundOf(c, part, area, colors, whose, master?.theme.part ?? null);
    if (paint !== null) return through({ ...paint, here: whose === "the slide's" });
  }
  return through(WHITE);
}

/** The theme colours a line may name, as a save reads them (diff-colours.ts). */
const NAMED = /^(?:dk1|lt1|dk2|lt2|tx1|tx2|bg1|bg2|accent[1-6])$/u;

/** A colour a piece or run sets for itself that is a theme colour as is, by its name, which follows the theme. */
export const nameOf = (c: ColorValue | null | undefined): string | null =>
  c != null && "slot" in c && c.mods.length === 0 && NAMED.test(c.slot) ? c.slot : null;

/** A colour words are drawn in: as a line says it (a theme colour a run sets by its name, else hex), and as drawn. */
export interface Ink {
  readonly said: string;
  readonly rgb: string;
}

/** A run's colour as a person sees it over what is behind it, where the colour it sets lets some of that through. */
export function inkOver(rgb: string, set: ColorValue | null | undefined, behind: string | null): string {
  const cover = set == null ? 1 : coverOf(set);
  return cover < 1 && behind !== null ? blended(rgb, cover, behind) : rgb;
}

/** A text piece's words: what they are drawn in, and whose colour that is. */
interface Inks {
  /** The colours they are drawn in, the most used first, at most two. */
  readonly inks: readonly Ink[];
  /** A run, a paragraph or the piece's own list style sets one, where its layout or theme gives the rest. */
  readonly own: boolean;
  /** What the first words are drawn in with no colour of their own. */
  readonly body: string | null;
}

/**
 * The colours a text piece's words are drawn in: a theme colour a run or the piece's own list style sets by its name,
 * as a save writes `words lt1 on …`, else as drawn `on` what is behind them.
 */
function wordColors(deck: DeckModel, s: SlideModel, path: readonly number[], p: PieceModel, on: Paint): Inks {
  let own = false;
  let body: string | null = null;
  const counts = new Map<string, { ink: Ink; n: number }>();
  p.text?.paragraphs.forEach((para, n) =>
    para.runs.forEach((r, j) => {
      if (r.kind !== "text" || r.text.trim() === "") return;
      try {
        const { color, from } = effectiveRun(deck, s, { piece: path }, n, j);
        const rgb = inkOver(color.rgb, r.props.color, on.rgb);
        own ||= from.color === "run" || from.color === "shape";
        body ??= bodyRun(deck, s, { piece: path }, n).color.rgb;
        const said = nameOf(from.color === "shape" ? writtenColor(deck, s, { piece: path }, n, j) : r.props.color) ?? rgb;
        const had = counts.get(said);
        counts.set(said, { ink: had?.ink ?? { said, rgb }, n: (had?.n ?? 0) + r.text.length });
      } catch {
        // A run the chain cannot reach is left out: its colour is not known here.
      }
    }),
  );
  const inks = [...counts.values()].sort((a, b) => b.n - a.n).slice(0, 2);
  return { inks: inks.map((x) => x.ink), own, body };
}

/** What is behind words as a line says it: a colour, or a picture's name, which names no fill a save could give. */
export const shownOf = (p: Paint): string =>
  p.rgb === null
    ? `${p.from ?? "a picture"} (its colour not read here)`
    : p.from === null
      ? (p.name ?? p.rgb)
      : `${p.from} (${p.rgb} there)`;

/** Below this contrast words barely show on what is behind them: a muted grey on white is about 1.8 to 1. */
const UNSEEN = 1.5;

/** A text piece's colours: its line's `words X on Y` fact, and the ⚑ line of words a viewer cannot read, or null. */
export interface WordsOn {
  readonly fact: string;
  /** What the words are on is the piece's own fill. */
  readonly own: boolean;
  readonly flag: string | null;
  /** The words' colours, what they are on, and what they would be on with the piece's own fill taken off. */
  readonly words: Inks;
  readonly on: Paint;
  readonly under: Paint;
  /** The piece itself sets the fill its words are on, where a shape's style may draw one. */
  readonly filled: boolean;
  /** The slide's theme through its colour map. */
  readonly theme: ColorContext;
}

/** The ⚑ of words in nearly the colour of a fill or background behind them, naming tx1 or bg1, whichever shows. */
function unseen(ink: Ink, on: Paint, colors: ColorContext): string | null {
  if (on.rgb === null || on.from !== null || contrast(ink.rgb, on.rgb) >= UNSEEN) return null;
  return `⚑ a viewer can hardly read these words, in nearly the colour behind them: write \`words ${showing(on.rgb, colors).slot}\` in its line`;
}

/** The theme's text or background colour, whichever shows more on `rgb`, and its contrast there. */
export function showing(rgb: string, colors: ColorContext): { readonly slot: "tx1" | "bg1"; readonly ratio: number } {
  const on = (slot: "tx1" | "bg1"): number => contrast(drawColor({ slot, mods: [] }, colors).rgb, rgb);
  const [light, dark] = [on("bg1"), on("tx1")];
  return light > dark ? { slot: "bg1", ratio: light } : { slot: "tx1", ratio: dark };
}

/** What is drawn behind the middle of a piece's words, by its own fill or below it. */
export type Ground = Pick<WordsOn, "own" | "on" | "under" | "filled">;

const isDrawn = (r: ParagraphModel["runs"][number]): boolean =>
  r.kind === "field" || (r.kind === "text" && r.text.trim() !== "");

const framedOn = (sf: SlideFit): Framed[] => sf.all.map(([p, , e]) => [p, e?.box ?? p.box, () => e?.drawn() ?? null]);

/**
 * What a slide draws behind an area of its piece at `at` of `sf.all`: the piece's own `fill` there, over what is below
 * the piece where that shows.
 */
export function paintIn(c: BehindCtx, sf: SlideFit, colors: ColorContext): (at: number, area: Box, fill: ColorValue | null) => Paint {
  const all = framedOn(sf);
  return (at, area, fill) => {
    const own: Paint | null = fill === null ? null : { rgb: drawColor(fill, colors).rgb, from: null, cover: coverOf(fill) };
    if (own?.cover === 1) return own;
    const below = under(c, sf.slide, all, at, area, colors);
    return own === null ? below : seenOver(own, below);
  };
}

/** The ground of each text piece of a slide that draws words or a field, members included. */
export function groundsOf(c: BehindCtx, sf: SlideFit, colors: ColorContext): Map<PieceModel, Ground> {
  const out = new Map<PieceModel, Ground>();
  const all = framedOn(sf);
  sf.all.forEach(([p, , e], at) => {
    if (p.hidden || p.kind === "group" || p.text === null || e === undefined) return;
    if (!p.text.paragraphs.some((x) => x.runs.some(isDrawn))) return;
    const area = union(e.words) ?? e.text ?? e.box;
    const mine = paintOf(c, sf.slide, p, e.box, area, colors, "its own");
    const below = under(c, sf.slide, all, at, area, colors);
    const filled = mine !== null && p.fill !== "inherited";
    out.set(p, { own: mine !== null, on: mine === null ? below : seenOver({ ...mine, here: filled }, below), under: below, filled });
  });
  return out;
}

/**
 * The colours a text piece sets itself, as its line says them with nothing beside it read: `words X on Y` on a fill of its
 * own, `words X` where its words alone have a colour of theirs; null for neither.
 */
export function ownColours(
  c: BehindCtx,
  slide: SlideModel,
  path: readonly number[],
  p: PieceModel,
  colors: ColorContext,
): { readonly fact: string | null; readonly filled: boolean } | null {
  if (p.kind === "group" || p.text?.paragraphs.some((x) => x.runs.some(isDrawn)) !== true) return null;
  const mine = paintOf(c, slide, p, p.box, p.box, colors, "its own");
  const { inks, own } = wordColors(c.deck, slide, path, p, mine ?? { rgb: null, from: null });
  const on = mine?.rgb == null ? "" : ` on ${shownOf(mine)}`;
  const named = inks.length > 0 && (own || on !== "");
  return { fact: named ? `words ${inks.map((w) => w.said).join(", ")}${on}` : null, filled: mine !== null };
}

/**
 * Each text piece of a slide, members included, with `words RRGGBB on RRGGBB`: its words' colours and what is drawn
 * behind their middle, and its ⚑ where its words barely show there. `colors`: the slide's theme through its colour map.
 */
export function colorFacts(
  c: BehindCtx,
  sf: SlideFit,
  colors: ColorContext,
  grounds: ReadonlyMap<PieceModel, Ground>,
): Map<PieceModel, WordsOn> {
  const out = new Map<PieceModel, WordsOn>();
  for (const [p, path] of sf.all) {
    const ground = grounds.get(p);
    const words = ground === undefined ? null : wordColors(c.deck, sf.slide, path, p, ground.on);
    const main = words?.inks[0];
    if (ground === undefined || words === null || main === undefined) continue;
    const fact = `words ${words.inks.map((w) => w.said).join(", ")} on ${shownOf(ground.on)}`;
    out.set(p, { ...ground, fact, flag: unseen(main, ground.on, colors), words, theme: colors });
  }
  return out;
}
