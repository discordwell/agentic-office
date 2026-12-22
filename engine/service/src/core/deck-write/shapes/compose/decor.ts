// What a composed piece draws besides its card, each in front of it in the op's group: a marker (a circle with a Lucide
// icon or a number in it), a chip above its words, a badge on the card's top edge, and bars at its foot. A filled shape
// here holds no text, and every text box is unfilled, so the overlap check reads them as one piece's parts. A chip with
// nothing else to draw is the same pill and words with no card.
import type { Box, PieceSlots, ShapeWords } from "@agentic-office/types";
import { iconGeometry, iconStroke } from "../../../icons/index.ts";
import type { Item } from "../told.ts";
import { spXml, type Para, type Px, type SpSpec } from "../xml.ts";
import { barRow, chipBox, MARKER_GAP, openingPt, type Frame, type Look, type Word } from "./card.ts";
import { box } from "./grid.ts";
import { BASE, IN, labelPt, pt } from "./looks.ts";
import type { Paint } from "../paint.ts";

/** What a badge is drawn with. */
export interface BadgeKit {
  readonly x: Px;
  readonly id: () => number;
  /** The pill's fill, and the ink its words take on it. */
  readonly badgeFill: Paint;
  readonly badgeInk: Paint;
  /** The width of its words at 100 pt, measured at plan. */
  readonly badgeWidth: number;
}

export interface DecorKit extends BadgeKit {
  /** The icon's Lucide name, resolved at plan; null for a number or none. */
  readonly icon: string | null;
  /** A chip's text width at 100 pt, measured at plan. */
  readonly chipWidth: number;
}

const filled = (id: number, name: string, b: Box, fill: Paint, prst = "ellipse"): SpSpec => ({
  id,
  name: `${name} ${id - 1}`,
  prst,
  box: b,
  fill,
  line: "none",
  paras: [],
  anchor: "ctr",
  textBox: false,
});

const words = (id: number, b: Box, para: Para, anchor: "t" | "ctr" = "ctr"): SpSpec => ({
  id,
  name: `TextBox ${id - 1}`,
  prst: "rect",
  box: b,
  fill: "none",
  line: null,
  paras: [para],
  anchor,
  textBox: true,
  insets: { l: 0, t: 0, r: 0, b: 0 },
});

const item = (k: Pick<DecorKit, "x">, sp: SpSpec, label: string, texts: readonly string[] = []): Item => ({
  xml: spXml(k.x, sp),
  box: sp.box,
  label,
  texts,
  id: sp.id,
  sp,
});

/** Where a part `h` tall stands so that the middle of the card's first line is its own. */
const onFirstLine = (card: Box, f: Frame, look: Look, opening: Word["part"], h: number): number =>
  card.y + f.top + (openingPt(opening, look) * 1.2 * 12_700 - h) / 2;

/** Where the marker's top is: inside the padding, or beside the first line of a tight card. */
export const markerTop = (card: Box, f: Frame, look: Look, opening: Word["part"]): number =>
  f.lead > 0 ? onFirstLine(card, f, look, opening, f.marker) : card.y + f.vpad;

/** The marker at the frame's place: at the left inside the padding. */
function marker(k: DecorKit, slots: PieceSlots, look: Look, card: Box, f: Frame, opening: Word["part"]): Item[] {
  if (f.marker === 0) return [];
  const at = box(card.x + f.pad, markerTop(card, f, look, opening), f.marker, f.marker);
  const circle = item(k, filled(k.id(), "Oval", at, look.tone.marker), "circle");
  if (k.icon !== null) {
    const size = Math.round(f.marker * 0.56);
    const inner = box(at.x + (f.marker - size) / 2, at.y + (f.marker - size) / 2, size, size);
    const geom = iconGeometry(k.x.a, k.icon);
    if (geom === null) return [circle];
    const id = k.id();
    const sp: SpSpec = {
      ...filled(id, "Icon", inner, "none", "rect"),
      line: look.tone.ink,
      geom,
      lineW: iconStroke(size),
      descr: `${k.icon} icon`,
    };
    return [circle, item(k, sp, `icon "${k.icon}"`)];
  }
  const para: Para = {
    text: slots.number ?? "",
    sizePt: pt(BASE.number * (look.tight ? 0.8 : 1), Math.min(look.k, 1.3)),
    bold: true,
    color: look.tone.ink,
    align: "ctr",
  };
  return [circle, item(k, words(k.id(), at, para), "text box", [para.text])];
}

/** A chip at x, y, at most `most` wide: a pill in the marker's colour, and its words over it. */
export function chip(
  k: DecorKit,
  slots: PieceSlots,
  look: Look,
  at0: { readonly x: number; readonly y: number; readonly most: number },
): Item[] {
  if (slots.chip === null) return [];
  const size = chipBox(look.k, k.chipWidth);
  const at = box(at0.x, at0.y, Math.min(size.w, at0.most), size.h);
  const para: Para = {
    ...slots.chip,
    sizePt: pt(BASE.chip, look.k),
    bold: true,
    color: look.tone.ink,
    align: "ctr",
  };
  return [
    item(
      k,
      { ...filled(k.id(), "Rounded Rectangle", at, look.tone.marker, "roundRect"), adj: 50_000 },
      "chip",
    ),
    item(k, words(k.id(), at, para), "text box", [slots.chip.text]),
  ];
}

/** A badge's pill's height at the scale. */
export const badgeH = (k: number): number => Math.round(0.3 * IN * Math.min(k, 1.2));

/** A badge's pill's width at the scale, as its words ask. */
export const badgeW = (width: number, k: number): number =>
  ((width * pt(BASE.badge, Math.min(k, 1.2))) / 100) * 1.12 + 0.36 * IN;

/** A badge: a pill, its top at `y`, centred on `cx`, at most `most` wide; its words in capitals. */
export function badgeAt(
  k: BadgeKit,
  slots: Pick<PieceSlots, "badge">,
  look: Pick<Look, "k">,
  at0: { readonly cx: number; readonly y: number; readonly most: number },
): Item[] {
  if (slots.badge === null) return [];
  const size = pt(BASE.badge, Math.min(look.k, 1.2));
  const h = badgeH(look.k);
  const w = Math.min(at0.most, badgeW(k.badgeWidth, look.k));
  const at = box(at0.cx - w / 2, at0.y, w, h);
  const para: Para = {
    ...slots.badge,
    sizePt: size,
    bold: true,
    color: k.badgeInk,
    align: "ctr",
    caps: 0,
  };
  return [
    item(k, filled(k.id(), "Rounded Rectangle", at, k.badgeFill, "roundRect"), "badge"),
    item(k, words(k.id(), at, para), "text box", [slots.badge.text]),
  ];
}

/** A badge centred on the card's top edge, in the card's marker's colour where the card has the badge's own. */
function badge(k: DecorKit, slots: PieceSlots, look: Look, card: Box): Item[] {
  const { fill, marker, ink } = look.tone;
  const same = fill !== "none" && k.badgeFill !== "none" && fill.ref === k.badgeFill.ref;
  return badgeAt(same ? { ...k, badgeFill: marker, badgeInk: ink } : k, slots, look, {
    cx: card.x + card.w / 2,
    y: card.y - badgeH(look.k) / 2,
    most: card.w - 0.2 * IN,
  });
}

/** Each value as a labelled bar on one scale, or one value filled in a track of its whole, at the card's foot. */
function bars(k: DecorKit, slots: PieceSlots, look: Look, card: Box, f: Frame): Item[] {
  const b = slots.bar;
  if (b === null || f.bars === 0) return [];
  const x = card.x + f.left;
  const w = card.w - f.left - f.right;
  let y = card.y + card.h - f.vpad - f.bars;
  const size = labelPt(look.k);
  const label = (said: ShapeWords, at: Box, align: Para["align"]): Item =>
    item(
      k,
      words(k.id(), at, { ...said, sizePt: size, bold: false, color: look.tone.muted, align }, "t"),
      "text box",
      [said.text],
    );
  const row = barRow(look.k);
  const barH = Math.round(row * 0.42);
  const track: Paint = look.tone.bare || look.fill === "none" ? { ref: "bg2" } : { ref: "bg1" };
  const out: Item[] = [];
  if (b.of !== null) {
    const v = b.values[0] ?? 0;
    out.push(item(k, filled(k.id(), "Rectangle", box(x, y, w, barH), track, "rect"), "bar"));
    out.push(
      item(
        k,
        filled(
          k.id(),
          "Rectangle",
          box(x, y, Math.max(1, (w * v) / b.of), barH),
          { ref: "accent1" },
          "rect",
        ),
        "bar",
      ),
    );
    const under = box(x, y + barH + 0.06 * IN, w, row - barH);
    if (b.labels[0] !== undefined) out.push(label(b.labels[0], under, "l"));
    if (b.labels[1] !== undefined) out.push(label(b.labels[1], under, "r"));
    return out;
  }
  const most = Math.max(...b.values, Number.EPSILON);
  // On a dark or accent1 card (a deck's own boxes, house.ts) an accent1 bar would vanish: it takes the text's colour.
  const dark = look.tone.text !== "none" && look.tone.text.ref === "bg1";
  const later: Paint = dark ? look.tone.text : { ref: "accent1" };
  for (const [i, v] of b.values.entries()) {
    const text = b.labels[i];
    if (text !== undefined) out.push(label(text, box(x, y, w, row - barH - 0.04 * IN), "l"));
    const bar = box(x, y + row - barH - 0.04 * IN, Math.max(0.06 * IN, (w * v) / most), barH);
    out.push(
      item(
        k,
        filled(k.id(), "Rectangle", bar, i === 0 ? { ref: "accent2" } : later, "rect"),
        "bar",
      ),
    );
    y += row;
  }
  return out;
}

/**
 * A piece's decor in front of its card: marker, chip, badge, bars. `inner` is where its words sit when they are centred
 * down a taller card (draw.ts): the marker, chip and bars go with the words, the badge stays on the card's edge.
 * `opening`: the part its words open with.
 */
export function decorOf(
  k: DecorKit,
  slots: PieceSlots,
  look: Look,
  card: Box,
  f: Frame,
  inner: Box = card,
  opening: Word["part"] = "heading",
): Item[] {
  const most = inner.w - f.left - f.right;
  const at = f.chipBeside
    ? {
        x: inner.x + inner.w - f.right - Math.min(most, chipBox(look.k, k.chipWidth).w),
        y: onFirstLine(inner, f, look, opening, f.chip),
        most,
      }
    : { x: inner.x + f.left, y: inner.y + f.top - f.chip - MARKER_GAP(look.k), most };
  const chipped = f.chip === 0 ? [] : chip(k, slots, look, at);
  return [
    ...marker(k, slots, look, inner, f, opening),
    ...chipped,
    ...badge(k, slots, look, card),
    ...bars(k, slots, look, inner, f),
  ];
}
