// The colours that stand alone in a deck: one slide alone draws a band or a panel in it, and it goes with nothing else
// the deck shows, neither a colour its other slides draw or write in nor one of its theme's they use. A person who asks
// for the same look means the colours that make the deck one; this one was put there once. Several on one slide are a
// code, as red, amber and green are, and stand for something.
import type { ColorValue } from "@agentic-office/contracts";
import { writtenColor, type DeckModel, type PieceModel, type SlideModel } from "../pml/index.ts";

type Rgb = readonly [number, number, number];
const rgbOf = (hex: string): Rgb => [0, 2, 4].map((k) => Number.parseInt(hex.slice(k, k + 2), 16)) as unknown as Rgb;
const hexOf = (c: readonly number[]): string => c.map((v) => Math.round(v).toString(16).padStart(2, "0")).join("").toUpperCase();
const light = ([r, g, b]: Rgb): number => (0.299 * r + 0.587 * g + 0.114 * b) / 255;
const chroma = (c: Rgb): number => (Math.max(...c) - Math.min(...c)) / 255;
function hue([r, g, b]: Rgb): number {
  const [top, low] = [Math.max(r, g, b), Math.min(r, g, b)];
  const d = top - low || 1;
  return 60 * (top === r ? ((g - b) / d + 6) % 6 : top === g ? (b - r) / d + 2 : (r - g) / d + 4);
}
const turned = (a: Rgb, b: Rgb): number => Math.abs(((hue(a) - hue(b) + 540) % 360) - 180);

/** The share of a slide from which a drawn shape is part of its look. */
const PANEL = 0.03;
/** A colour this far round the wheel from every other goes with none of them. */
const AWAY = 40;
const VIVID = 0.3;
/** Two colours of one lightness, so that the words on one read on the other. */
const LIKE = 0.25;

export interface LoneColour {
  readonly rgb: string;
  /** The slide that draws it, by its place from 0. */
  readonly slide: number;
  /** What a new deck in this one's look has there: a colour of its own as light, or its main one made as light. */
  readonly instead: string;
}

interface Shown {
  readonly slides: Set<number>;
  /** The largest share of a slide a shape without words covers in it. */
  panel: number;
}

const every = (ps: readonly PieceModel[]): PieceModel[] => ps.flatMap((p) => [p, ...every(p.children)]);
const isAccent = (c: ColorValue): boolean => "slot" in c && /^accent[1-6]$/u.test(c.slot);

/** The colour each paragraph of a slide's text boxes and shapes begins in, where the slide writes one. */
function inks(deck: DeckModel, slide: SlideModel, ps: readonly PieceModel[], path: readonly number[] = []): ColorValue[] {
  return ps.flatMap((p, i) => {
    const piece = [...path, i];
    const own = (p.text?.paragraphs ?? []).flatMap((para, k) => {
      const run = para.runs.findIndex((r) => r.kind === "text" && r.text.trim() !== "");
      return run < 0 ? [] : (writtenColor(deck, slide, { piece }, k, run) ?? []);
    });
    return [...own, ...inks(deck, slide, p.children, piece)];
  });
}

/** The deck's main colour as light as `c`. */
function toned(main: Rgb, c: Rgb): string {
  const [is, wanted] = [light(main), light(c)];
  const [end, share] = wanted > is ? [255, (wanted - is) / (1 - is)] : [0, 1 - wanted / is];
  return hexOf(main.map((v) => v * (1 - share) + end * share));
}

function shownIn(deck: DeckModel): { readonly shown: ReadonlyMap<string, Shown>; readonly themed: boolean } {
  const all = deck.size.cx * deck.size.cy;
  const shown = new Map<string, Shown>();
  let themed = false;
  deck.slides.forEach((s, i) => {
    const add = (c: ColorValue, panel: number): void => {
      themed ||= isAccent(c);
      if (!("rgb" in c)) return;
      const key = c.rgb.toUpperCase();
      const was = shown.get(key) ?? { slides: new Set<number>(), panel: 0 };
      was.slides.add(i);
      was.panel = Math.max(was.panel, panel);
      shown.set(key, was);
    };
    for (const p of every(s.pieces)) {
      const worded = p.text?.paragraphs.some((x) => x.runs.length > 0) === true;
      if (typeof p.fill === "object") add(p.fill, worded ? 0 : (p.box.w * p.box.h) / all);
    }
    for (const c of inks(deck, s, s.pieces)) add(c, 0);
  });
  return { shown, themed };
}

const accentsOf = (deck: DeckModel): string[] =>
  deck.masters.flatMap((m) => Object.entries(m.theme.colors).flatMap(([slot, rgb]) => (/^accent/u.test(slot) ? [rgb.toUpperCase()] : [])));

export function loneColours(deck: DeckModel): LoneColour[] {
  const { shown, themed } = shownIn(deck);
  const colours = [...shown].map(([rgb, v]) => ({ rgb, c: rgbOf(rgb), ...v }));
  const often = colours.filter((x) => x.slides.size > 1).sort((a, b) => b.slides.size - a.slides.size || b.panel - a.panel);
  const own = [...often.map((x) => x.rgb), ...(themed ? accentsOf(deck) : [])].map(rgbOf).filter((k) => chroma(k) > VIVID / 2);
  const [main] = own;
  if (main === undefined) return [];
  const once = colours.filter((x) => x.slides.size === 1 && x.panel >= PANEL && chroma(x.c) >= VIVID);
  return once.flatMap(({ rgb, c, slides }) => {
    const [slide = 0] = slides;
    if (once.some((o) => o.rgb !== rgb && o.slides.has(slide)) || own.some((k) => turned(k, c) < AWAY)) return [];
    const like = own.find((k) => Math.abs(light(k) - light(c)) < LIKE);
    return [{ rgb, slide, instead: like === undefined ? toned(main, c) : hexOf(like) }];
  });
}
