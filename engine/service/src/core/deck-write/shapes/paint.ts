// A new shape's colours: a theme slot or mapped name is written as sent, "none" draws nothing, a hex the slide's
// theme holds is written as that slot, and any other hex is off_theme with the nearest slots. Text on a fill takes the
// slide's text or background colour, whichever has the higher contrast on the fill drawn, so it reads on every theme.
import type { ColorValue, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, ThemeSlot } from "@agentic-office/types";
import { contrast } from "../../checks/sheet-look.ts";
import {
  drawColor,
  layoutOf,
  masterOf,
  type ColorMap,
  type SlideModel,
} from "../../pml/index.ts";
import { firstColor } from "../../pml/color.ts";
import { A } from "../../pml/xml.ts";
import { tokenizeXml } from "../../xml/tokenize.ts";
import type { DeckWork } from "../work.ts";

/** A theme colour, drawn as it is or, for a composed piece's quiet text and hairlines, lighter. */
export type Paint = { readonly ref: string; readonly mod?: keyof typeof LIGHTER } | "none";

/** What a shape is drawn in: a theme colour, or the one its line gives in six hex digits. */
export type Drawn = Paint | { readonly rgb: string };

/** lumMod and lumOff of a lighter colour: muted text at two thirds, a faint hairline at a fifth. */
export const LIGHTER = { muted: [65_000, 35_000], faint: [20_000, 80_000] } as const;

export const SLOTS: readonly ThemeSlot[] = [
  "dk1",
  "lt1",
  "dk2",
  "lt2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
];
const MAPPED: ReadonlySet<string> = new Set(["tx1", "bg1", "tx2", "bg2"]);
const HEX = /^#?[0-9a-fA-F]{6}$/u;

/** What the colours a slide draws are read from: the deck, and its parts as a plan holds them. */
export type OnDeck = Pick<DeckWork, "state" | "plan">;

/** How far apart two colours are, six hex digits each: the sum of the squares of their channels' differences. */
export function distance(a: string, b: string): number {
  const c = (h: string, k: number): number => Number.parseInt(h.slice(k, k + 2), 16);
  return [0, 2, 4].reduce((s, k) => s + (c(a, k) - c(b, k)) ** 2, 0);
}

export function theme(w: OnDeck, slide: SlideModel): Readonly<Record<ThemeSlot, string>> | null {
  return masterOf(w.state.deck, slide)?.theme.colors ?? null;
}

/** The colour sent for `field`, or why it is refused. */
export function paintOf(
  w: DeckWork,
  slide: SlideModel,
  sent: string,
  field: string,
  what: "color" | "fill",
  anchor: AnchorId | null,
): Paint | RefusalReason {
  if (sent === "none") return "none";
  if ((SLOTS as readonly string[]).includes(sent) || MAPPED.has(sent)) return { ref: sent };
  if (!HEX.test(sent))
    return {
      code: "invalid_input",
      issues: [
        {
          path: field,
          problem: `"${sent}" is not a theme colour`,
          expected: 'a theme colour such as "accent1", "bg2" or "tx1", or "none"',
          didYouMean: null,
        },
      ],
    };
  const rgb = sent.replace("#", "").toUpperCase();
  const colors = theme(w, slide);
  const slot = SLOTS.find((s) => colors?.[s]?.toUpperCase() === rgb);
  if (slot !== undefined) {
    w.facts.notes.push({
      note: "deck_repaired",
      rule: "color_as_slot",
      field,
      from: sent,
      to: slot,
      anchor,
    });
    return { ref: slot };
  }
  const nearest = SLOTS.map((s) => ({ slot: s, rgb: colors?.[s] ?? "000000" }))
    .sort((x, y) => distance(x.rgb, rgb) - distance(y.rgb, rgb))
    .slice(0, 3);
  return { code: "off_theme", anchor, what, sent, nearest, options: [] };
}

/** The slide's colour map: its own, else its layout's, else its master's. */
const mapOf = (w: OnDeck, slide: SlideModel): ColorMap | null =>
  slide.clrMapOvr ??
  layoutOf(w.state.deck, slide)?.clrMapOvr ??
  masterOf(w.state.deck, slide)?.clrMap ??
  null;

/** The colour a paint draws on the slide, through its colour map. */
export function rgbOf(w: OnDeck, slide: SlideModel, p: Drawn): string | null {
  if (p === "none") return null;
  if ("rgb" in p) return p.rgb;
  const [colors, map] = [theme(w, slide), mapOf(w, slide)];
  const slot = (MAPPED.has(p.ref) ? map?.[p.ref as "tx1"] : p.ref) as ThemeSlot | undefined;
  const rgb = slot === undefined ? null : (colors?.[slot] ?? null);
  if (rgb === null || colors === null || map === null || p.mod === undefined) return rgb;
  const [mod, off] = LIGHTER[p.mod];
  return drawColor({ rgb, mods: [`lumMod=${mod}`, `lumOff=${off}`] }, { theme: colors, map }).rgb;
}

const BG = /<(?:\w+:)?bg>[\s\S]*?<\/(?:\w+:)?bg>/u;
const BG_COLOR = /<(?:\w+:)?(schemeClr|srgbClr) val="(\w+)"/u;

/** The colour the slide's background draws: its own p:bg, else its layout's, else its master's; null for none. */
export function backgroundOf(w: OnDeck, slide: SlideModel): string | null {
  const parts = [
    slide.part,
    layoutOf(w.state.deck, slide)?.part,
    masterOf(w.state.deck, slide)?.part,
  ];
  for (const part of parts) {
    const bg = part === undefined ? undefined : BG.exec(w.plan.tokens(part).source)?.[0];
    if (bg === undefined) continue;
    const c = BG_COLOR.exec(bg);
    if (c === null) return null;
    return c[1] === "srgbClr" ? (c[2] ?? null) : rgbOf(w, slide, { ref: c[2] ?? "" });
  }
  return null;
}

const isLight = (rgb: string): boolean => {
  const c = (k: number): number => Number.parseInt(rgb.slice(k, k + 2), 16);
  return 0.299 * c(0) + 0.587 * c(2) + 0.114 * c(4) > 150;
};

/** The slide is drawn on a dark background, as a starter's closing slide is. */
export function onDark(w: OnDeck, slide: SlideModel): boolean {
  const rgb = backgroundOf(w, slide);
  return rgb !== null && !isLight(rgb);
}

/**
 * Text that reads on the fill, or on the slide's background where the fill is none: of the slide's text and
 * background colours (tx1, bg1, through its colour map), the one with the higher contrast on it.
 */
export const textOn = (w: OnDeck, slide: SlideModel, fill: Drawn): Paint =>
  textOver(w, slide, fill === "none" ? backgroundOf(w, slide) : rgbOf(w, slide, fill));

/** The same on a colour drawn, six hex digits; the slide's text colour where it is not known. */
export function textOver(w: OnDeck, slide: SlideModel, rgb: string | null): { readonly ref: string } {
  const text = rgbOf(w, slide, { ref: "tx1" });
  const back = rgbOf(w, slide, { ref: "bg1" });
  if (rgb === null || text === null || back === null) return { ref: "tx1" };
  return { ref: contrast(back, rgb) > contrast(text, rgb) ? "bg1" : "tx1" };
}

/** The colour a value the file writes draws on the slide; null where the slide's theme does not say. */
export function drawnRgb(w: OnDeck, slide: SlideModel, c: ColorValue): string | null {
  const [colors, map] = [theme(w, slide), mapOf(w, slide)];
  return colors === null || map === null ? null : drawColor(c, { theme: colors, map }).rgb;
}

/** The least contrast at which a card is seen on the slide it stands on. */
const SEEN = 1.25;
/** Whether a fill is seen on the slide's background; true where either is no one colour. */
export function showsOn(w: DeckWork, slide: SlideModel, fill: Paint): boolean {
  const [own, under] = [rgbOf(w, slide, fill), backgroundOf(w, slide)];
  return own === null || under === null || contrast(own, under) >= SEEN;
}

/**
 * Whether words of `pt` points in a colour as the file writes it read on the slide's background; true where that is no
 * one colour.
 */
export function readsOnSlide(
  w: DeckWork,
  slide: SlideModel,
  c: ColorValue,
  pt: number,
  bold: boolean,
): boolean {
  const [ink, under] = [drawnRgb(w, slide, c), backgroundOf(w, slide)];
  return ink === null || under === null || contrast(ink, under) >= leastFor(pt, bold);
}

/**
 * Whether the colour a written element draws, an a:solidFill or a style's a:lnRef, is as hard to see on the slide's
 * background as words of `pt` points in it are to read; false where either is no one colour.
 */
export function faintOn(w: DeckWork, slide: SlideModel, xml: string, pt: number): boolean {
  const r = tokenizeXml(xml.replace(/^<(?:(\w+):)?\w+/u, (tag, pfx?: string) => `${tag} xmlns${pfx === undefined ? "" : `:${pfx}`}="${A}"`));
  const c = r.ok ? firstColor(r.tokens, r.tokens.root) : null;
  return c !== null && !readsOnSlide(w, slide, c, pt, false);
}

/** WCAG 2's least contrast for text: 3 to 1 at 18 pt and over, or 14 pt and over in bold; 4.5 to 1 under that. */
export const leastFor = (pt: number, bold: boolean): number => (pt >= 18 || (bold && pt >= 14) ? 3 : 4.5);

/**
 * An ink given to words for emphasis, such as an accent, kept where it reads on the fill under them at their size,
 * else the ink textOn picks on that fill.
 */
export function inkOn(
  w: DeckWork,
  slide: SlideModel,
  ink: Paint,
  fill: Paint,
  pt: number,
  bold: boolean,
): Paint {
  const own = rgbOf(w, slide, ink);
  const under = fill === "none" ? backgroundOf(w, slide) : rgbOf(w, slide, fill);
  if (own === null || under === null) return ink;
  return contrast(own, under) >= leastFor(pt, bold) ? ink : textOn(w, slide, fill);
}
