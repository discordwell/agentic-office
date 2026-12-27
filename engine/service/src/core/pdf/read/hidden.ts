// Hidden facts: what a person would not see but a reader of the file's text, or an agent, would. Text that is
// invisible outside an OCR layer over a scan, white on nothing darker, outside the crop box, or under a later opaque
// fill or image (the drawn-box "redaction"); hidden fields and notes; scripts; layers that start off; and earlier
// revisions. Printed in every header.
import type { EngineDoc, PdfHiddenFact } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import { quoted } from "./layers-off.ts";
import { isAcross, outsideCrop, type EngineChar, type PlacedChar } from "./lines.ts";
import type { PastEdge, UnseenWords } from "./model.ts";
import { isGenerated, isSpace } from "./spaces.ts";
import { COVERING, coverOf, coveredBy, isWhite } from "./text-kind.ts";

type PageObject = Awaited<ReturnType<EngineDoc["objects"]>>[number];

export interface PageHiddenInput {
  /** 1-based. */
  readonly page: number;
  readonly chars: readonly EngineChar[];
  readonly objects: readonly PageObject[];
  readonly w: number;
  readonly h: number;
  /** The white characters its drawing shows on a ground the objects do not tell (white.ts). */
  readonly shown?: ReadonlySet<EngineChar>;
}

export const holds = (outer: Rect, inner: Rect, slack = 0.5): boolean =>
  inner.x0 >= outer.x0 - slack &&
  inner.x1 <= outer.x1 + slack &&
  inner.top >= outer.top - slack &&
  inner.bottom <= outer.bottom + slack;

export const centre = (r: Rect): Rect => {
  const x = (r.x0 + r.x1) / 2;
  const y = (r.top + r.bottom) / 2;
  return { x0: x, x1: x, top: y, bottom: y };
};

/** An image, or a path that fills with no transparency: it hides what it is drawn over. */
const opaque = (o: PageObject): boolean =>
  o.opaque && (o.kind === "image" || (o.kind === "path" && o.fill !== null));
/** Paint that a white glyph would show against. */
const darkUnder = (o: PageObject): boolean =>
  o.kind === "image" || (o.kind === "path" && o.fill !== null && !isWhite(o.fill));

/** A page whose covering image is a scan: its invisible text is the scan's OCR layer, not hidden text. */
export const hasScan = (objects: readonly PageObject[], w: number, h: number): boolean =>
  coveredBy(objects.filter((o) => o.kind === "image").map((o) => o.rect), w, h);

export const invisible = (c: EngineChar): boolean => c.mode === 3 || c.mode === 7 || c.alpha === 0;

/** White on no darker paint drawn before it, as far as the page's objects tell. */
export const whiteOnWhite = (c: EngineChar, objects: readonly PageObject[]): boolean =>
  !invisible(c) &&
  isWhite(c.color) &&
  !objects.some((o) => o.index < c.obj && darkUnder(o) && holds(o.rect, centre(c.rect)));

const whiteChar = (c: EngineChar, p: PageHiddenInput): boolean =>
  whiteOnWhite(c, p.objects) && p.shown?.has(c) !== true;

/** A character no person sees on the page: white on white, or invisible with no scan under it. */
export const unseen = (c: PlacedChar, p: PageHiddenInput, scan: boolean): boolean =>
  (c.invisible && !scan) || whiteChar(c.c, p);

/** A fill a person reads as black: each channel at most a fifth of full. */
export const dark = (rgb: string | null): boolean =>
  rgb !== null &&
  /^#[0-9a-f]{6}$/iu.test(rgb) &&
  [1, 3, 5].every((i) => Number.parseInt(rgb.slice(i, i + 2), 16) <= 0x33);

/**
 * The black boxes the page's content draws: opaque fills of a dark colour, at least 3 points each way and under half
 * the page, with no visible text drawn on them (a heading's dark band carries its words), as a person draws a box over
 * what they withhold; no letters drawn by their outlines, as some printers write them. Where each sits is the read's to
 * say.
 */
export function darkBoxes(p: PageHiddenInput): Rect[] {
  const shown = p.chars.filter((c) => !isGenerated(c) && !invisible(c) && c.ch.trim() !== "");
  const fills = p.objects.flatMap((o) =>
    o.kind === "path" && o.opaque && o.solid !== false && dark(o.fill) && coverOf(o.rect, p.w, p.h) < 0.5
      ? [{ rect: o.rect, first: o.index, area: areaOf(o.rect) }]
      : [],
  );
  const boxes = tiled(fills).filter(
    (b) =>
      b.rect.x1 - b.rect.x0 >= 3 &&
      b.rect.bottom - b.rect.top >= 3 &&
      coverOf(b.rect, p.w, p.h) < 0.5 &&
      !shown.some((c) => c.obj > b.first && holds(b.rect, centre(c.rect))),
  );
  return joined(boxes.map((b) => b.rect));
}

interface Piece {
  readonly rect: Rect;
  /** The index of its first drawn path. */
  readonly first: number;
  /** The area its paths fill. */
  readonly area: number;
}

const areaOf = (r: Rect): number => (r.x1 - r.x0) * (r.bottom - r.top);

/** A rectangle's position across or down, and its band the other way to the half point: a row's or a column's key. */
const AXES = {
  across: { from: (r: Rect) => r.x0, to: (r: Rect) => r.x1, band: (r: Rect) => [r.top, r.bottom] },
  down: { from: (r: Rect) => r.top, to: (r: Rect) => r.bottom, band: (r: Rect) => [r.x0, r.x1] },
} as const;

/** Pieces of one band that meet end to end along `axis`, each run as one piece while its paths fill nine tenths of it. */
function runsAlong(pieces: readonly Piece[], axis: keyof typeof AXES): Piece[] {
  const a = AXES[axis];
  const bands = new Map<string, Piece[]>();
  for (const p of pieces) {
    const key = a
      .band(p.rect)
      .map((v) => Math.round(v * 2))
      .join(" ");
    bands.set(key, [...(bands.get(key) ?? []), p]);
  }
  const out: Piece[] = [];
  for (const band of bands.values()) {
    let run: Piece | null = null;
    for (const p of [...band].sort((x, y) => a.from(x.rect) - a.from(y.rect))) {
      const rect: Rect | null =
        run === null || a.from(p.rect) > a.to(run.rect) + 0.5
          ? null
          : {
              x0: Math.min(run.rect.x0, p.rect.x0),
              top: Math.min(run.rect.top, p.rect.top),
              x1: Math.max(run.rect.x1, p.rect.x1),
              bottom: Math.max(run.rect.bottom, p.rect.bottom),
            };
      if (run !== null && rect !== null && run.area + p.area >= 0.9 * areaOf(rect))
        run = { rect, first: Math.min(run.first, p.first), area: run.area + p.area };
      else {
        if (run !== null) out.push(run);
        run = p;
      }
    }
    if (run !== null) out.push(run);
  }
  return out;
}

/**
 * Fills that tile one rectangle edge to edge, as one: a box may be drawn as many thin strips, each under the size
 * test alone. A run that leaves gaps, as a barcode's bars do, stays apart.
 */
const tiled = (fills: readonly Piece[]): Piece[] => runsAlong(runsAlong(fills, "across"), "down");

/** Boxes that touch, or sit within 2 points of each other, as one: a bar drawn as a run of cells is one box. */
function joined(boxes: readonly Rect[]): Rect[] {
  const near = (a: Rect, b: Rect): boolean =>
    a.x0 <= b.x1 + 2 && b.x0 <= a.x1 + 2 && a.top <= b.bottom + 2 && b.top <= a.bottom + 2;
  const out: Rect[] = [];
  for (const box of boxes) {
    let r = box;
    for (let i = out.length - 1; i >= 0; i--) {
      const o = out[i];
      if (o === undefined || !near(o, r)) continue;
      r = {
        x0: Math.min(o.x0, r.x0),
        top: Math.min(o.top, r.top),
        x1: Math.max(o.x1, r.x1),
        bottom: Math.max(o.bottom, r.bottom),
      };
      out.splice(i, 1);
    }
    out.push(r);
  }
  return out;
}

/**
 * The characters a later opaque fill or image hides, by their index in the page's characters: drawn text, and on a
 * scan the invisible layer's words under a box drawn after the scan.
 */
export function coveredChars(p: PageHiddenInput): Set<number> {
  const covers = coversOn(p);
  return new Set(p.chars.flatMap((c, i) => (covers(c).length > 0 ? [i] : [])));
}

/** What covers a character of the page, in the order it is drawn. */
export function coversOn(p: PageHiddenInput): (c: EngineChar) => PageObject[] {
  const scans = p.objects.filter(
    (o) => o.kind === "image" && coverOf(o.rect, p.w, p.h) >= COVERING,
  );
  const paint = p.objects.filter(opaque);
  const fills = paint.filter((o) => !scans.includes(o));
  const afterScan = (o: PageObject): boolean => scans.some((s) => o.index > s.index);
  return (c) => {
    if (isGenerated(c) || outsideCrop(c.rect, p.w, p.h)) return [];
    // A text layer's glyph boxes are its font's, often taller than the word a box was drawn over: its centre decides.
    if (invisible(c)) return fills.filter((o) => holds(o.rect, centre(c.rect)) && afterScan(o));
    // Words under a scan's picture are what was read off it, but for a mark set across the page.
    return c.obj < 0 ? [] : (isAcross(c) ? paint : fills).filter((o) => o.index > c.obj && holds(o.rect, c.rect));
  };
}

/** The least share of a letter's height and width that hides enough of it to spoil it, and the least height, in points, of what does. */
const CUT = { high: 0.3, wide: 0.5, least: 2 } as const;

/** What is drawn over a part of a character of the page: a box drawn too large over the line beside it. */
export function cutsOn(p: PageHiddenInput): (c: EngineChar) => PageObject[] {
  const paint = p.objects.filter((o) => opaque(o) && o.rect.bottom - o.rect.top >= CUT.least && coverOf(o.rect, p.w, p.h) < COVERING);
  const cuts = ({ rect: r }: EngineChar, { rect: o }: PageObject): boolean =>
    Math.min(r.bottom, o.bottom) - Math.max(r.top, o.top) >= CUT.high * (r.bottom - r.top) &&
    Math.min(r.x1, o.x1) - Math.max(r.x0, o.x0) >= CUT.wide * (r.x1 - r.x0);
  return (c) => (isGenerated(c) || invisible(c) || c.obj < 0 || c.ch.trim() === "" ? [] : paint.filter((o) => o.index > c.obj && cuts(c, o)));
}

type TextFact = Extract<PdfHiddenFact, { readonly chars: number; readonly page: number }>["fact"];

/** Characters of a page that no person sees, and why. */
type UnseenChars = readonly [TextFact, readonly EngineChar[]];

/**
 * The characters of one page no person sees, by why, `hidden` the ones covered (coveredChars); a fact of blanks alone is
 * none, as a template's spacers are.
 */
export function textFacts(p: PageHiddenInput, hidden: ReadonlySet<number>): UnseenChars[] {
  const scan = hasScan(p.objects, p.w, p.h);
  const drawn = p.chars.filter((c) => !isGenerated(c));
  const inside = drawn.filter((c) => !outsideCrop(c.rect, p.w, p.h));
  const visible = inside.filter((c) => !invisible(c));
  const covered = p.chars.filter((_, i) => hidden.has(i));
  const facts = [
    ["invisible_text", scan ? [] : inside.filter((c) => invisible(c))],
    ["white_text", visible.filter((c) => whiteChar(c, p))],
    ["text_outside_crop", drawn.filter((c) => outsideCrop(c.rect, p.w, p.h))],
    ["covered_text", covered],
  ] as const;
  return facts.filter(([, cs]) => cs.some((c) => c.ch.trim() !== ""));
}

/** The text facts of one page, counting every character the file draws, blanks between words included. */
export const pageTextFacts = (page: number, facts: readonly UnseenChars[]): PdfHiddenFact[] =>
  facts.map(([fact, cs]) => ({ fact, page, chars: cs.length }));

/** Two letters or figures: a lone one past an edge, or a mark, is no words. */
const WORDS = /[\p{L}\p{N}].*[\p{L}\p{N}]/u;

/** The first words of each text fact of one page, but those a box covers, which the page's text names where they stand. */
export const unseenWords = (chars: readonly EngineChar[], facts: readonly UnseenChars[]): UnseenWords[] =>
  facts.flatMap(([fact, cs]) => {
    const own = new Set(cs);
    const text = quoted(chars, (c) => own.has(c));
    return fact === "covered_text" || !WORDS.test(text) ? [] : [{ fact, text }];
  });

/** The words past a page's edges, line for line as the file writes them. */
export function pastEdge(chars: readonly EngineChar[], w: number, h: number): PastEdge[] {
  const lines: { text: string; past: boolean; shows: boolean }[] = [];
  let line = { text: "", past: false, shows: false };
  const end = (): void => {
    lines.push(line);
    line = { text: "", past: false, shows: false };
  };
  for (const c of chars) {
    if (/[\r\n]/u.test(c.ch)) end();
    else if (isGenerated(c) || isSpace(c.ch)) line.text += " ";
    else if (outsideCrop(c.rect, w, h)) line = { text: line.text + c.ch, past: true, shows: line.shows };
    else line.shows = true;
  }
  end();
  return lines.flatMap((l) => (l.past && WORDS.test(l.text) ? [{ text: l.text.replace(/\s+/gu, " ").trim(), whole: !l.shows }] : []));
}
