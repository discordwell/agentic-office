// A composed piece's look: the type scale every piece of one op shares, grown or shrunk by one factor so the pieces
// fill their area, and the colours of each tone, drawn from the theme so every deck's pieces stay in its palette. Ink
// follows the fill: dark text on a light fill, light text on a dark one. On a dark slide (a starter's closing slide) a
// card is accent1, an emphasised one light, and bare text light.
import type { PieceTone } from "@agentic-office/types";
import { houseFloor, leastSize } from "../../../pieces/house.ts";
import { effectiveRun, type SlideModel } from "../../../pml/index.ts";
import type { Placed } from "../../content-area.ts";
import type { DeckWork } from "../../work.ts";
import { onDark, showsOn, textOn, type Paint } from "../paint.ts";

/** Sizes in points at scale 1; the scale runs from SCALES' last to its first. Text at 1 is 15 pt. */
export const BASE = {
  label: 12,
  heading: 17,
  stat: 40,
  text: 15,
  title: 15,
  badge: 10,
  chip: 13,
  number: 15,
  join: 28,
  step: 18,
} as const;
/**
 * The factors, largest first: text from 24 pt down to 9 pt, in smaller steps where a point tells more. An op takes
 * those of scalesFor, down to the least of its deck; pieces that do not fit at the last of them are refused (plan.ts).
 */
export const SCALES: readonly number[] = [1.6, 1.5, 1.4, 1.3, 1.2, 1.1, 1, 0.95, 0.9, 0.85, 0.8, 0.75, 0.7, 0.65, 0.6];
/** The most a figure grows to, in points, however much room it has. */
export const STAT_CAP: number = 66;

export const IN: number = 914_400;
/** A card's padding at scale 1; a tenth of a narrower card's width. */
export const PAD: number = Math.round(0.2 * IN);
/** The space between pieces, rows and parts. */
export const GAP: number = Math.round(0.25 * IN);
/** The same space between the pieces of an op laid tight. */
export const TIGHT_GAP: number = Math.round(0.15 * IN);
/** A marker circle's diameter at scale 1. */
export const MARKER: number = Math.round(0.52 * IN);

export const pt = (base: number, k: number): number => Math.round(base * k * 2) / 2;

/**
 * The largest scale an op may take: its text at the size the slide's own text takes in the placeholder it fills (the
 * layout's body, 24 pt in a starter), so pieces never outgrow the deck's words; 15 to 24 pt.
 */
export function topScale(w: DeckWork, at: Placed): number {
  const ph = at.placeholder;
  const size =
    ph === null || (ph.piece.text?.paragraphs.length ?? 0) === 0
      ? BASE.text * 1.6
      : effectiveRun(w.state.deck, at.slide.slide, { piece: ph.path }, 0, 0).sizePt;
  return Math.min(1.6, Math.max(1, size / BASE.text));
}

/**
 * The scales an op takes on its place, largest first, up to topScale: `own`, those whose text is at the size the deck's
 * cards take or over (pieces/house.ts: 14 pt, less on a slide less high, or the least of the deck's own cards'), the
 * top's own at least; and `less`, the ones under it, down to the least a card's words are written at.
 */
export function scalesFor(w: DeckWork, at: Placed): { readonly own: readonly number[]; readonly less: readonly number[] } {
  const top = topScale(w, at);
  const { deck } = w.state;
  const allowed = SCALES.filter((k) => k <= top && pt(BASE.text, k) >= leastSize(deck));
  const floor = Math.min(houseFloor(deck), pt(BASE.text, allowed[0] ?? 1));
  const least = allowed.length === 0 ? [1] : allowed;
  const own = least.filter((k) => pt(BASE.text, k) >= floor);
  return { own, less: least.slice(own.length) };
}

/** The least the words of cards at scale k go down to where a point less keeps a word from standing alone. */
export function floorAt(w: DeckWork, k: number): number {
  const house = houseFloor(w.state.deck);
  return pt(BASE.text, k) >= house ? house : leastSize(w.state.deck);
}

/** A label's size: smaller than the words under it, and as small as them where they are under its own. */
export const labelPt = (k: number): number => Math.max(pt(BASE.label, k), Math.min(BASE.label, pt(BASE.text, k)));

/** The colours of one tone on one slide. */
export interface Tone {
  readonly fill: Paint;
  readonly line: Paint | null;
  /** Body text, a heading, a figure, a quiet label. */
  readonly text: Paint;
  readonly strong: Paint;
  readonly stat: Paint;
  readonly muted: Paint;
  /** A marker's circle and the icon or number in it. */
  readonly marker: Paint;
  readonly ink: Paint;
  /** No box: no padding either. */
  readonly bare: boolean;
  /** It stands on a block the layout draws in its fill (block.ts), so it draws none itself. */
  readonly sunk?: true;
}

const FILLS: Readonly<Record<PieceTone, Paint>> = {
  tint: { ref: "bg2" },
  plain: { ref: "bg1" },
  dark: { ref: "tx2" },
  accent: { ref: "accent1" },
  none: "none",
};
/** On a dark slide: cards in accent1, the emphasised one light, an accent card warm. */
const ON_DARK: Readonly<Record<PieceTone, Paint>> = {
  tint: { ref: "accent1" },
  plain: { ref: "accent1" },
  dark: { ref: "bg1" },
  accent: { ref: "accent2" },
  none: "none",
};

export function toneOf(w: DeckWork, slide: SlideModel, tone: PieceTone): Tone {
  const night = onDark(w, slide);
  const own = (night ? ON_DARK : FILLS)[tone];
  // On a field of accent1, or of a colour near it, a card in accent1 is none: there it is a light one.
  const fill: Paint = night && !showsOn(w, slide, own) ? { ref: "bg2" } : own;
  const onFill = textOn(w, slide, fill);
  const dark = onFill !== "none" && onFill.ref === "bg1";
  const line: Paint | null = tone === "plain" && !night ? { ref: "tx1", mod: "faint" } : "none";
  // An accent card is accent1 on a light slide, where a chip or a circle in accent1 would not show.
  const light = tone === "accent" && (dark || !night);
  const marker: Paint = light ? { ref: "bg1" } : dark ? { ref: "accent2" } : { ref: "accent1" };
  const ink: Paint = tone === "accent" && dark ? { ref: "accent1" } : textOn(w, slide, marker);
  // An accent card's heading and figure take its text colour, on a light accent as on a dark one: tx2 or accent1 on
  // an accent fill can fall under 2 to 1.
  if (!dark)
    return {
      fill,
      line,
      text: { ref: "tx1" },
      strong: tone === "accent" ? { ref: "tx1" } : { ref: "tx2" },
      stat: tone === "accent" ? { ref: "tx1" } : { ref: "accent1" },
      muted: { ref: "tx1", mod: "muted" },
      marker,
      ink,
      bare: tone === "none",
    };
  return {
    fill,
    line,
    text: { ref: "bg1" },
    strong: { ref: "bg1" },
    stat: tone === "accent" ? { ref: "bg1" } : { ref: "accent2" },
    muted: { ref: "bg2" },
    marker,
    ink,
    bare: tone === "none",
  };
}

/**
 * A timeline step's colours. It draws no card, so its words take the slide's own colours whatever its tone; a step
 * marked `accent` or `dark` draws its marker in the deck's second colour (light on a dark slide), so it reads first.
 */
export function stepTone(w: DeckWork, slide: SlideModel, tone: PieceTone): Tone {
  const own = toneOf(w, slide, "none");
  if (tone !== "accent" && tone !== "dark") return own;
  const marker: Paint = onDark(w, slide) ? { ref: "bg1" } : { ref: "accent2" };
  return { ...own, marker, ink: textOn(w, slide, marker) };
}
