// The colours and faces a deck's slides show, put in the theme of a deck made like it. A deck drawn by hand states them
// on every piece and leaves the theme as its program made it; the new deck's theme names them, so its charts, tables and
// new pieces come in them, and one change there changes them all. A theme whose colours the slides do show stays.
import type { ColorValue, ThemeSlot } from "@agentic-office/contracts";
import type { DeckModel, MasterModel, PieceModel, SlideModel } from "../pml/index.ts";
import { effectiveRun, layoutOf, masterOf, writtenColor } from "../pml/index.ts";
import type { Seen } from "./seen.ts";

type Rgb = readonly [number, number, number];
const rgbOf = (hex: string): Rgb => [0, 2, 4].map((k) => Number.parseInt(hex.slice(k, k + 2), 16)) as unknown as Rgb;
const light = ([r, g, b]: Rgb): number => (0.299 * r + 0.587 * g + 0.114 * b) / 255;
/** How far a colour is from grey, 0 to 1. */
const chroma = (c: Rgb): number => (Math.max(...c) - Math.min(...c)) / 255;
const apart = (a: string, b: string): number => {
  const [x, y] = [rgbOf(a), rgbOf(b)];
  return Math.hypot(x[0] - y[0], x[1] - y[1], x[2] - y[2]);
};
const hex = (c: Rgb): string => c.map((v) => Math.round(Math.min(255, Math.max(0, v))).toString(16).padStart(2, "0")).join("").toUpperCase();
const mixed = (a: string, b: string, share: number): string => {
  const [x, y] = [rgbOf(a), rgbOf(b)];
  return hex([0, 1, 2].map((i) => (x[i] ?? 0) * (1 - share) + (y[i] ?? 0) * share) as unknown as Rgb);
};

/** The colours of a deck's slides: each by the slides that show it by hand, and how many show one of the theme's. */
interface Shown {
  readonly byHand: ReadonlyMap<string, { readonly slides: number; readonly area: number; readonly filled: boolean }>;
  readonly themed: number;
}

const everyPiece = (ps: readonly PieceModel[]): PieceModel[] => ps.flatMap((p) => [p, ...everyPiece(p.children)]);

function wordColours(deck: DeckModel, slide: SlideModel): ColorValue[] {
  const walk = (ps: readonly PieceModel[], path: readonly number[]): ColorValue[] =>
    ps.flatMap((p, i) => {
      const piece = [...path, i];
      const own = (p.text?.paragraphs ?? []).flatMap((para, k) => {
        const run = para.runs.findIndex((r) => r.kind === "text" && r.text.trim() !== "");
        const c = run < 0 ? null : writtenColor(deck, slide, { piece }, k, run);
        return c === null ? [] : [c];
      });
      return [...own, ...walk(p.children, piece)];
    });
  return walk(slide.pieces, []);
}

const ACCENT = /^accent[1-6]$/u;
const cellFills = (source: string): string[] =>
  [...source.matchAll(/<(?:\w+:)?tcPr\b[^>]*>(?:(?!<\/(?:\w+:)?tcPr>)[\s\S])*?<(?:\w+:)?solidFill><(?:\w+:)?srgbClr val="([0-9A-Fa-f]{6})"/gu)].map((m) => (m[1] ?? "").toUpperCase());

/** Whether the slide's layout or master draws a shape in an accent of the theme. */
function drawsAccent(deck: DeckModel, slide: SlideModel): boolean {
  const drawn = [...(layoutOf(deck, slide)?.shapes ?? []), ...(masterOf(deck, slide)?.shapes ?? [])];
  return everyPiece(drawn).some((p) => typeof p.fill === "object" && "slot" in p.fill && ACCENT.test(p.fill.slot));
}

function shownBy(deck: DeckModel, master: MasterModel, source: (s: SlideModel) => string): Shown {
  const byHand = new Map<string, { slides: number; area: number; filled: boolean }>();
  let themed = 0;
  const all = deck.size.cx * deck.size.cy;
  for (const slide of deck.slides) {
    if (slide.master !== master.part) continue;
    const here = new Map<string, { area: number; filled: boolean }>();
    let accents = drawsAccent(deck, slide);
    const add = (c: ColorValue, share: number, filled: boolean): void => {
      if ("slot" in c && ACCENT.test(c.slot)) accents = true;
      if (!("rgb" in c)) return;
      const key = c.rgb.toUpperCase();
      const was = here.get(key);
      here.set(key, { area: (was?.area ?? 0) + share, filled: filled || was?.filled === true });
    };
    for (const p of everyPiece(slide.pieces)) if (typeof p.fill === "object") add(p.fill, (p.box.w * p.box.h) / all, true);
    for (const c of wordColours(deck, slide)) add(c, 0.01, false);
    const text = source(slide);
    for (const c of new Set(cellFills(text))) add({ rgb: c, mods: [] }, 0.05, true);
    const ground = GROUND.exec(text)?.[1];
    if (ground !== undefined) add({ rgb: ground, mods: [] }, 1, true);
    if (accents) themed++;
    for (const [key, v] of here) {
      const was = byHand.get(key) ?? { slides: 0, area: 0, filled: false };
      byHand.set(key, { slides: was.slides + 1, area: was.area + v.area, filled: was.filled || v.filled });
    }
  }
  return { byHand, themed };
}

export type Colours = Readonly<Partial<Record<ThemeSlot, string>>>;
export interface Palette {
  readonly colours: Colours;
  /** The slides are dark with light words: the theme's text colour is its light one. */
  readonly dark: boolean;
}

/** The words' colours, each by the characters in it, over the grounds of the slides. */
function inks(deck: DeckModel, master: MasterModel): readonly string[] {
  const votes = new Map<string, number>();
  for (const slide of deck.slides)
    if (slide.master === master.part)
      for (const c of wordColours(deck, slide)) if ("rgb" in c) votes.set(c.rgb.toUpperCase(), (votes.get(c.rgb.toUpperCase()) ?? 0) + 1);
  return [...votes].sort((a, b) => b[1] - a[1]).map(([k]) => k);
}

const GROUND = /<(?:\w+:)?bg>(?:(?!<\/(?:\w+:)?bg>)[\s\S])*?<(?:\w+:)?srgbClr val="([0-9A-Fa-f]{6})"/u;

/** The colour most slides lie on, by hand: a background, or a shape as large as the slide; null where most have none. */
function groundOf(deck: DeckModel, slides: readonly SlideModel[], source: (s: SlideModel) => string): string | null {
  const votes = new Map<string, number>();
  for (const s of slides) {
    const under = s.pieces.find((p) => p.box.w >= deck.size.cx * 0.97 && p.box.h >= deck.size.cy * 0.97 && typeof p.fill === "object")?.fill;
    const rgb = typeof under === "object" && "rgb" in under ? under.rgb : GROUND.exec(source(s))?.[1];
    if (rgb !== undefined) votes.set(rgb.toUpperCase(), (votes.get(rgb.toUpperCase()) ?? 0) + 1);
  }
  const won = [...votes].sort((a, b) => b[1] - a[1])[0];
  return won !== undefined && won[1] * 2 > slides.length ? won[0] : null;
}

/** The colours a chart's series are drawn in by hand, in order. */
const seriesIn = (chart: string): string[] =>
  [...chart.matchAll(/<c:ser>[\s\S]*?<\/c:ser>/gu)].flatMap(([ser]) => {
    const own = /<c:spPr>(?:(?!<\/c:spPr>)[\s\S])*?<a:srgbClr val="([0-9A-Fa-f]{6})"/u.exec(ser)?.[1];
    return own === undefined ? [] : [own.toUpperCase()];
  });

/** The colours the theme of a deck like this one takes, none of `lone`; empty where its slides show the theme's own. */
export function paletteOf(deck: DeckModel, master: MasterModel, source: (s: SlideModel) => string, charts: readonly string[] = [], lone: ReadonlySet<string> = new Set()): Palette {
  const colours = coloursOf(deck, master, source, charts.flatMap(seriesIn), lone);
  if (colours.accent1 === undefined) return { colours, dark: false };
  const ground = groundOf(deck, deck.slides.filter((s) => s.master === master.part), source);
  const words = inks(deck, master);
  const deep = words.find((k) => light(rgbOf(k)) < 0.35 && chroma(rgbOf(k)) < 0.25);
  if (ground === null || light(rgbOf(ground)) >= 0.35)
    return { colours: { ...colours, ...(deep === undefined ? {} : { dk1: deep }) }, dark: false };
  const pale = words.find((k) => light(rgbOf(k)) > 0.7 && chroma(rgbOf(k)) < 0.25) ?? "FFFFFF";
  const card = colours.dk2 !== undefined && colours.dk2 !== ground ? colours.dk2 : mixed(ground, "FFFFFF", 0.08);
  return { colours: { ...colours, dk1: ground, lt1: pale, dk2: card, lt2: pale }, dark: true };
}

function coloursOf(deck: DeckModel, master: MasterModel, source: (s: SlideModel) => string, series: readonly string[], lone: ReadonlySet<string>): Colours {
  const { byHand, themed } = shownBy(deck, master, source);
  const ranked = [...byHand].sort(([, a], [, b]) => b.slides - a.slides || b.area - a.area);
  const hand = ranked[0]?.[1].slides ?? 0;
  if (hand < 2 || hand <= themed) return {};
  const usual = ranked.filter(([k, v]) => v.slides > 1 || (v.area > 0.02 && !lone.has(k)));
  const at = (want: (c: Rgb, v: { filled: boolean }) => boolean, not: readonly (string | undefined)[] = []): string | undefined =>
    usual.find(([k, v]) => want(rgbOf(k), v) && not.every((n) => n === undefined || apart(n, k) > 60))?.[0];
  const main = at((c) => chroma(c) > 0.25 && light(c) > 0.12 && light(c) < 0.8);
  const deep = at((c, v) => light(c) < 0.35 && light(c) > 0.02 && (v.filled || chroma(c) > 0.1));
  // A new chart draws its series in the accents, in order: as the deck's own charts draw theirs.
  const drawn = series.filter((k, i) => light(rgbOf(k)) < 0.85 && series.indexOf(k) === i);
  const accent1 = drawn[0] ?? main ?? deep;
  if (accent1 === undefined) return {};
  const accent2 = drawn[1] ?? at((c) => chroma(c) > 0.25 && light(c) > 0.12 && light(c) < 0.85, [accent1]) ?? mixed(accent1, "FFFFFF", 0.4);
  const dk2 = deep ?? mixed(accent1, "000000", 0.45);
  const lt2 = at((c, v) => light(c) > 0.86 && light(c) < 0.995 && v.filled) ?? mixed(accent1, "FFFFFF", 0.9);
  return {
    dk2,
    lt2,
    accent1,
    accent2,
    accent3: apart(dk2, accent1) > 60 ? dk2 : mixed(accent1, "000000", 0.4),
    accent4: mixed(accent1, "FFFFFF", 0.45),
    accent5: mixed(accent2, "000000", 0.35),
    accent6: "8A8F98",
  };
}

/** The faces the theme takes: the one most titles show and the one most other words do, where they are not its own. */
export function facesOf(deck: DeckModel, master: MasterModel, titles: readonly Seen[], others: readonly Seen[]): { readonly major?: string; readonly minor?: string } {
  const most = (ps: readonly Seen[]): string | undefined => {
    const votes = new Map<string, number>();
    for (const s of ps) {
      if (s.slide.master !== master.part || s.look === null) continue;
      const i = s.piece.text?.paragraphs.findIndex((p) => p.runs.some((r) => r.kind === "text")) ?? -1;
      if (i < 0) continue;
      const face = effectiveRun(deck, s.slide, { piece: [s.at] }, i, 0).face;
      votes.set(face, (votes.get(face) ?? 0) + s.look.words.length);
    }
    return [...votes].sort((a, b) => b[1] - a[1])[0]?.[0];
  };
  const [major, minor] = [most(titles), most(others)];
  const { fonts } = master.theme;
  return {
    ...(major === undefined || major === fonts.major.latin ? {} : { major }),
    ...(minor === undefined || minor === fonts.minor.latin ? {} : { minor }),
  };
}
