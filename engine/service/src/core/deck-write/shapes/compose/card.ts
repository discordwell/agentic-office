// A composed piece's own box and text: a card whose text is its named parts and text lines in the order written,
// set at the op's scale, with insets that keep its marker, chip, badge and bars clear of the text. A chip with nothing
// else to draw is its pill alone, with no card. Everything else a piece draws is decor.ts's, in front of the card in
// its group, so no overlap flag fires on a piece's own parts (core/fit/overlap.ts never flags an unfilled member in
// front of its group's shape, nor shapes whose meeting holds no text). A card laid tight has a smaller marker beside its
// first line, and its chip at that line's end, where a marker and a chip above the words take lines of their own.
import type { Box, NewShape, PieceSlots, ShapeWords } from "@agentic-office/types";
import { adjOf, CORNER } from "../line-up.ts";
import type { Paint } from "../paint.ts";
import { wordsAlone, type Para, type SpSpec } from "../xml.ts";
import { BASE, IN, labelPt, MARKER, PAD, pt, type Tone } from "./looks.ts";

const ALIGN = { left: "l", center: "ctr", right: "r" } as const;

/** How one piece is drawn at the op's scale: its tone, its figure's size, where its marker sits. */
export interface Look {
  readonly k: number;
  /** Its text's size, in points, where a paragraph names none. */
  readonly textPt: number;
  readonly statPt: number;
  readonly tone: Tone;
  /** The card's fill: the tone's, or the one the piece sends, resolved against the theme. */
  readonly fill: Paint;
  /** Each of the piece's own paragraphs' colour as sent and resolved; null: the tone's text colour. */
  readonly colors: readonly (Paint | null)[];
  readonly markerLeft: boolean;
  /** Its marker is small and stands beside its first line, with no height of its own. */
  readonly tight: boolean;
  /** A card of a column: a list's row, with slimmer padding above and below. */
  readonly list: boolean;
  /**
   * A wide list's row sets its heading in a column this wide beside its text, and a banner its figure (needs.ts); 0:
   * above it.
   */
  readonly side: number;
}

/** A card's insets and what they make room for, in EMU. */
export interface Frame {
  readonly pad: number;
  /** The padding above and below: `pad`, or less in a list's row. */
  readonly vpad: number;
  readonly top: number;
  readonly left: number;
  readonly right: number;
  readonly bottom: number;
  /** The marker's diameter, 0 for none. */
  readonly marker: number;
  /** The bars' block at the card's foot, 0 for none. */
  readonly bars: number;
  /** The chip's pill, its height; 0 for none. */
  readonly chip: number;
  /** The chip stands at the end of the first line, not above the words. */
  readonly chipBeside: boolean;
  /** How far the first line stands in, for the marker beside it; 0 for none. */
  readonly lead: number;
}

/**
 * A list's row pads above and below at this share of a card's padding, so that in a column of four or five the
 * padding and the gaps do not take half the height and keep the type small.
 */
const LIST_PAD = 0.6;
/** A tight card's padding, as a share of another's. */
const TIGHT_PAD = 0.7;
/** The space between a list row's side heading and its text. */
export const SIDE_GAP: number = Math.round(0.3 * IN);

/** A tight card's marker at scale 1: a little taller than a heading's line. */
const TIGHT_MARKER = Math.round(0.36 * IN);
export const markerSize = (k: number, tight = false): number =>
  Math.round((tight ? TIGHT_MARKER : MARKER) * Math.min(Math.max(k, 0.8), 1.3));
export const MARKER_GAP = (k: number): number => Math.round(0.16 * IN * Math.min(k, 1.2));
/** One bar's label line and bar, at the scale. */
export const barRow = (k: number): number => Math.round((0.24 + 0.26) * IN * Math.min(k, 1.3));

/** A chip's pill at the scale: as wide as its words, `w100` wide at 100 pt, and its padding; a line and padding tall. */
export function chipBox(k: number, w100: number): { readonly w: number; readonly h: number } {
  const size = pt(BASE.chip, k);
  const m = Math.min(k, 1.2);
  return {
    w: Math.round(((w100 * size) / 100) * 1.04 + 0.5 * IN * m),
    h: Math.round(size * 12_700 * 1.25 + 0.12 * IN * m),
  };
}

/** A piece with a chip and nothing else to draw: its pill alone, with no card. */
export const chipOnly = (s: NewShape, slots: PieceSlots): boolean =>
  slots.chip !== null &&
  s.paragraphs.length === 0 &&
  [slots.label, slots.heading, slots.stat, slots.icon, slots.number, slots.badge, slots.bar].every(
    (x) => x === null,
  );

/** The part of a card its words open with. */
export const openingOf = (s: NewShape, slots: PieceSlots): Word["part"] | null => wordsOf(s, slots, false)[0]?.part ?? null;

/** The size of a card's opening words, in points. */
export const openingPt = (part: Word["part"], look: Look): number =>
  part === "stat" ? look.statPt : part === "text" ? look.textPt : part === "label" ? labelPt(look.k) : pt(BASE.heading, look.k);

/** Whether a tight card's marker stands beside its first line: not a label's, over which it would reach the next line. */
function besideFirst(s: NewShape, slots: PieceSlots, look: Look): boolean {
  const first = openingOf(s, slots);
  if (!look.tight || look.markerLeft || first === null || first === "label") return false;
  return (s.align ?? "left") === "left" && (first !== "text" || s.paragraphs[0]?.bullet !== true);
}

export function frameOf(s: NewShape, slots: PieceSlots, look: Look, width: number, chipBeside = false): Frame {
  const { k } = look;
  const pad = look.tone.bare
    ? 0
    : Math.round(Math.min(PAD * Math.min(k, 1.3), width / 10) * (look.tight ? TIGHT_PAD : 1));
  const vpad = look.list ? Math.round(pad * LIST_PAD) : pad;
  const corner = s.geometry === "roundRect" && !look.tone.bare ? CORNER : 0;
  const marker = slots.icon !== null || slots.number !== null ? markerSize(k, look.tight) : 0;
  const beside = marker > 0 && besideFirst(s, slots, look);
  const room = marker === 0 || beside ? 0 : marker + MARKER_GAP(k);
  const badge = slots.badge === null ? 0 : Math.round(0.08 * IN);
  const chip = slots.chip === null || chipOnly(s, slots) ? 0 : chipBox(k, 0).h;
  const values = slots.bar === null ? 0 : slots.bar.of === null ? slots.bar.values.length : 1;
  const bars =
    values === 0
      ? 0
      : values * barRow(k) + (slots.bar?.of === null ? 0 : Math.round(0.28 * IN * k));
  return {
    pad,
    vpad,
    top:
      vpad +
      corner +
      badge +
      (look.markerLeft ? 0 : room) +
      (chip === 0 || chipBeside ? 0 : chip + MARKER_GAP(k)),
    left: pad + corner + (look.markerLeft ? room : 0) + look.side,
    right: pad + corner,
    bottom: vpad + corner + (bars === 0 ? 0 : bars + MARKER_GAP(k)),
    marker,
    bars,
    chip,
    chipBeside: chip > 0 && chipBeside,
    lead: beside ? marker + Math.round(0.75 * MARKER_GAP(k)) : 0,
  };
}

/** What a card with a side column sets in it: its figure, or with none its heading. */
export const asideOf = (slots: PieceSlots): "stat" | "heading" => (slots.stat === null ? "heading" : "stat");

/** One of a card's paragraphs: a named part, or its text paragraph i. */
export type Word =
  | { readonly part: "label" | "heading" | "stat" }
  | { readonly part: "text"; readonly i: number };

/**
 * A card's paragraphs in the order drawn: as its slots' order gives them, then what that leaves out, as label, heading,
 * stat, then text. The part set beside the text (`side`) is no paragraph.
 */
export function wordsOf(s: NewShape, slots: PieceSlots, side: boolean): Word[] {
  const out: Word[] = [];
  let text = 0;
  for (const p of [...slots.order, "label", "heading", "stat"] as const) {
    if (p === "text") {
      if (text < s.paragraphs.length) out.push({ part: "text", i: text++ });
    } else if (slots[p] !== null && !(side && p === asideOf(slots)) && !out.some((w) => w.part === p))
      out.push({ part: p });
  }
  while (text < s.paragraphs.length) out.push({ part: "text", i: text++ });
  return out;
}

const NO_WORDS: ShapeWords = { text: "" };
/** What a card's paragraph says, with its marks. */
export const saidIn = (s: NewShape, slots: PieceSlots, w: Word): ShapeWords =>
  wordsAlone((w.part === "text" ? s.paragraphs[w.i] : slots[w.part]) ?? NO_WORDS);

/** The card's paragraphs, in wordsOf's order, each at the op's scale unless it names a size. */
export function parasOf(s: NewShape, slots: PieceSlots, look: Look, lead: number): Para[] {
  const { k, tone } = look;
  const align = s.align === null ? "l" : ALIGN[s.align];
  const own = (w: Word): Omit<Para, "align" | "before"> => {
    if (w.part === "text") {
      const q = s.paragraphs[w.i];
      return {
        ...saidIn(s, slots, w),
        sizePt: q?.sizePt ?? s.sizePt ?? look.textPt,
        bold: q?.bold ?? s.bold ?? false,
        color: look.colors[w.i] ?? tone.text,
      };
    }
    if (w.part === "label")
      return { ...saidIn(s, slots, w), sizePt: labelPt(k), bold: true, color: tone.muted };
    if (w.part === "heading")
      return {
        ...saidIn(s, slots, w),
        sizePt: pt(BASE.heading, k),
        bold: true,
        color: tone.strong,
      };
    return { ...saidIn(s, slots, w), sizePt: look.statPt, bold: true, color: tone.stat };
  };
  return wordsOf(s, slots, look.side > 0).map((w, n) => ({
    ...own(w),
    align,
    ...(lead === 0 ? {} : { indent: n === 0 ? lead : 0 }),
    ...(n === 0 ? {} : { before: Math.round(pt(5, k) * 100) }),
  }));
}

/**
 * The card at its box, its text from the top inside the frame's insets. A frame's insets are measured from the card's
 * edge; PowerPoint and core/fit set a rounded card's text inside the preset's own text rectangle first, so the card
 * carries its insets less that rectangle's, measured and written alike. Else the corner counts twice, and PowerPoint
 * breaks a figure the measure keeps on one line.
 */
export function cardSpec(
  s: NewShape,
  slots: PieceSlots,
  look: Look,
  at: { readonly id: number; readonly box: Box; readonly frame: Frame },
): SpSpec {
  const geometry = s.geometry === "rect" || look.tone.bare ? "rect" : "roundRect";
  const own = geometry === "roundRect" ? CORNER : 0;
  const f = at.frame;
  return {
    id: at.id,
    name: `Rounded Rectangle ${at.id - 1}`,
    prst: geometry,
    box: at.box,
    fill: look.tone.sunk === true ? "none" : look.fill,
    line: look.tone.line,
    paras: parasOf(s, slots, look, f.lead),
    anchor: "t",
    textBox: look.tone.bare,
    insets: { l: f.left - own, t: f.top - own, r: f.right - own, b: f.bottom - own },
    ...(geometry === "roundRect" ? { adj: adjOf(at.box) } : {}),
  };
}

/**
 * A wide list's row's heading, or a banner's figure, in its own column left of the card's text: an unfilled text box in
 * front of the card, the figure in the middle of its height.
 */
export function sideSpec(
  slots: PieceSlots,
  look: Look,
  at: { readonly id: number; readonly box: Box },
): SpSpec {
  const figure = asideOf(slots) === "stat";
  return {
    id: at.id,
    name: `TextBox ${at.id - 1}`,
    prst: "rect",
    box: at.box,
    fill: "none",
    line: null,
    paras: [
      {
        ...(slots[asideOf(slots)] ?? NO_WORDS),
        sizePt: figure ? look.statPt : pt(BASE.heading, look.k),
        bold: true,
        color: figure ? look.tone.stat : look.tone.strong,
        align: "l",
      },
    ],
    anchor: figure ? "ctr" : "t",
    textBox: true,
    insets: { l: 0, t: 0, r: 0, b: 0 },
  };
}
