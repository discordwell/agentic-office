// Text layout: a text body laid out in its box with its runs' effective looks and the font measurements behind the
// seam. The result says the height the text needs against the box's, the lines of each paragraph, the widest line, the
// area the lines cover, and a status: fits, may_overflow or overflows within a 2% band for measured fits, and fits or
// may_overflow for approximate ones, which never say overflows. Empty lines after the last words draw nothing: a body
// needs no room for them, but where the box or a table's row grows to hold them, or where they push the words up, in a
// box that holds its text at its middle or its foot.
import type { FitStatus, FontMetricsSource, FontShown } from "@agentic-office/contracts";
import { wholeEmu, type Box, type Emu } from "@agentic-office/types";
import { effectivePara, type TextAt } from "../pml/index.ts";
import type { DeckModel, EffectivePara, SlideModel, Spacing, TextBody } from "../pml/index.ts";
import { breakLines, type Line } from "./lines.ts";
import { bulletWidth, MASTER_UNIT, measureParagraph, type Measurer } from "./measure.ts";
import { bodySettings, type BodySettings } from "./settings.ts";
import { inShape, inTextArea } from "./text-area.ts";

/** Kerning is not applied, so a measured fit is sure only outside this share of the box (inferred). */
const MEASURED_BAND = 0.02;
/** An approximate fit says fits only below this share of the box, as a substitute's widths spread about 13%. */
const APPROXIMATE_FITS = 0.85;

export interface BodyLayout {
  readonly needs: Emu;
  readonly has: Emu;
  /** Lines per paragraph. */
  readonly lines: readonly number[];
  /** Each paragraph's lines by the characters each holds (lines.ts `count`), for a view that names a break. */
  readonly counts: readonly (readonly number[])[];
  /** Each paragraph's line heights after line spacing, and its space before (none on the first) and after, in EMU. */
  readonly heights: readonly (readonly number[])[];
  readonly spacing: readonly (readonly [before: number, after: number])[];
  /** The widest line's right end, from its column's left edge. */
  readonly widest: Emu;
  readonly status: FitStatus;
  /** The empty lines after the last words that `needs` leaves out, and the height needed with them; null for none. */
  readonly blankEnd: { readonly lines: number; readonly needs: Emu } | null;
  readonly metrics: "measured" | "approximate";
  /** Approximate only through substitutes measured wider than their faces (fonts.ts): no more lines than laid out. */
  readonly wider: boolean;
  /** It holds East Asian letters, whose lines some faces and programs draw taller than laid out here. */
  readonly tall: boolean;
  readonly faces: readonly FontShown[];
  readonly why: string | null;
  /** The area its lines and bullets cover through its last words, from the box's top left in its unturned frame; null when
   * not computed. */
  readonly covered: Box | null;
  /**
   * Each line that holds words, in the same frame, in order, a paragraph's first line from its bullet: an empty
   * paragraph's line between two takes room in `covered` but draws nothing. Empty when not computed or set in columns.
   */
  readonly words: readonly Box[];
  readonly settings: BodySettings | null;
}

export interface LayoutOptions {
  /** The shrink scale in percent, and the line spacing it takes off in points of percent. */
  readonly scale?: number;
  readonly lnSpcReduction?: number;
  /** The points each run and end mark is laid out at, by its own; absent: its own. `isEmpty`: the end mark of a paragraph with nothing in it. */
  readonly size?: (pt: number, isEmpty: boolean) => number;
}

export interface LaidParagraph {
  readonly lines: readonly Line[];
  /** Each line's height after line spacing. */
  readonly heights: readonly number[];
  readonly before: number;
  readonly after: number;
  readonly align: EffectivePara["align"];
  /** How far left of its first line's words the paragraph draws its bullet or number; 0 for none. */
  readonly hang: number;
}

const EMU_PER_PT = 12_700;

function spaced(s: Spacing, lh: number, reduction: number): number {
  return "pts" in s ? s.pts * EMU_PER_PT : (lh * Math.max(s.pct - reduction, 0)) / 100;
}

/** Space before or after: points as given, a percentage of the paragraph's first run's size (calibration.ts). */
function amount(s: Spacing, sizeEmu: number): number {
  return "pts" in s ? s.pts * EMU_PER_PT : (sizeEmu * s.pct) / 100;
}

export function notComputed(has: number, why: string, faces: readonly FontShown[]): BodyLayout {
  return {
    needs: 0 as Emu,
    has: wholeEmu(has),
    lines: [],
    counts: [],
    heights: [],
    spacing: [],
    widest: 0 as Emu,
    status: "not_computed",
    blankEnd: null,
    metrics: "approximate",
    wider: false,
    tall: false,
    faces,
    why,
    covered: null,
    words: [],
    settings: null,
  };
}

function settingsReason(s: BodySettings): string | null {
  if (s.vert !== "horz") return "vertical text";
  if (s.warp !== null) return "WordArt";
  return null;
}

/** Each paragraph's lines and heights; a string when one cannot be laid out. */
export function paragraphs(
  m: Measurer,
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  body: TextBody,
  s: BodySettings & { column: number; reduction: number },
): { laid: LaidParagraph[]; approximate: boolean; wider: boolean; tall: boolean } | string {
  const laid: LaidParagraph[] = [];
  let approximate = false;
  let unsure = false;
  let tall = false;
  for (const [i, p] of body.paragraphs.entries()) {
    const ep = effectivePara(deck, slide, at, i);
    const mp = measureParagraph(m, deck, slide, at, p, i);
    if (mp.notComputed !== null) return mp.notComputed;
    approximate ||= mp.approximate;
    unsure ||= mp.approximate && !mp.wider;
    tall ||= mp.tall;
    const bullet = ep.bullet.kind !== "none" && mp.glyphs.length > 0;
    const bw = bullet ? bulletWidth(m, deck, slide, ep.bullet, mp) : 0;
    // PowerPoint draws a bullet at the lesser of marL and marL + indent and the words from the greater, past the
    // bullet, with a positive indent too.
    const mark = Math.min(ep.marL, ep.marL + ep.indent);
    const first = bullet ? Math.max(ep.marL, ep.marL + ep.indent, mark + bw) : ep.marL + ep.indent;
    const lines = breakLines(mp.glyphs, {
      first,
      rest: ep.marL,
      // PowerPoint breaks in whole master units.
      column: Math.floor(s.column / MASTER_UNIT) * MASTER_UNIT,
      wrap: s.wrap === "square",
      emptyLh: mp.emptyLh,
    });
    const size = mp.firstSizePt * EMU_PER_PT;
    laid.push({
      lines,
      heights: lines.map((l) => spaced(ep.lineSpacing, l.lh, s.reduction)),
      // PowerPoint lays no space before a body's first paragraph.
      before: i === 0 ? 0 : amount(ep.before, size),
      after: amount(ep.after, size),
      align: ep.align,
      hang: bullet ? first - mark : 0,
    });
  }
  return { laid, approximate, wider: approximate && !unsure, tall };
}

const sum = (xs: readonly number[]): number => xs.reduce((a, b) => a + b, 0);
const paraHeight = (p: LaidParagraph): number => p.before + sum(p.heights) + p.after;

/**
 * The paragraphs through the last line that holds words. PowerPoint's shrink counts no empty line after it: counted,
 * a shrunk body that ends in empty paragraphs can overflow at PowerPoint's own stored scale.
 */
function throughWords(laid: readonly LaidParagraph[]): LaidParagraph[] {
  const i = laid.findLastIndex((p) => p.lines.some((l) => l.width > 0));
  const last = laid[i];
  if (last === undefined) return [];
  const k = last.lines.findLastIndex((l) => l.width > 0);
  const lines = last.lines.slice(0, k + 1);
  return [...laid.slice(0, i), { ...last, lines, heights: last.heights.slice(0, k + 1) }];
}

/** The column height that holds the text in n columns filled one after another. */
function columnHeight(laid: readonly LaidParagraph[], n: number): number {
  const blocks = laid.flatMap((p) =>
    p.heights.map(
      (h, k) => h + (k === 0 ? p.before : 0) + (k === p.heights.length - 1 ? p.after : 0),
    ),
  );
  const total = sum(blocks);
  if (n <= 1 || blocks.length === 0) return total;
  const fits = (h: number): boolean => {
    let cols = 1;
    let used = 0;
    for (const b of blocks) {
      if (used > 0 && used + b > h) [cols, used] = [cols + 1, 0];
      used += b;
    }
    return cols <= n;
  };
  let [lo, hi] = [Math.max(...blocks, total / n), total];
  for (let k = 0; k < 40 && hi - lo > 1; k++) {
    const mid = (lo + hi) / 2;
    if (fits(mid)) hi = mid;
    else lo = mid;
  }
  return hi;
}

/** The height the paragraphs take in n columns filled one after another. */
export const heightOf = (laid: readonly LaidParagraph[], n: number): number =>
  n > 1 ? columnHeight(laid, n) : sum(laid.map(paraHeight));

/** The share of a box that text may need for its fit to say fits. */
export function fitShare(metrics: BodyLayout["metrics"]): number {
  return metrics === "approximate" ? APPROXIMATE_FITS : 1 - MEASURED_BAND;
}

/** The share of its height a box sized for text gives it, so that its fit says fits and a taller line has room. */
export const roomShare = (l: Pick<BodyLayout, "metrics" | "tall">): number =>
  fitShare(l.tall ? "approximate" : l.metrics);

function status(needs: number, has: number, approximate: boolean, wider: boolean): FitStatus {
  // Faces narrower than their substitutes need no more than measured: within the box, they fit.
  if (wider) return needs <= has ? "fits" : "may_overflow";
  if (approximate) return needs < has * APPROXIMATE_FITS ? "fits" : "may_overflow";
  if (needs <= has * (1 - MEASURED_BAND)) return "fits";
  return needs <= has * (1 + MEASURED_BAND) ? "may_overflow" : "overflows";
}

const RANK: Readonly<Record<FitStatus, number>> = {
  fits: 0,
  may_overflow: 1,
  overflows: 2,
  not_computed: 3,
};

function lineLeft(l: Line, align: EffectivePara["align"]): number {
  if (align === "ctr") return l.start + (l.avail - l.width) / 2;
  return align === "r" ? l.start + l.avail - l.width : l.start;
}

/** Where line k of a paragraph draws, from its column's left: its words, and on the first line the bullet before them. */
function span(p: LaidParagraph, k: number): { left: number; right: number } {
  const l = p.lines[k];
  if (l === undefined) return { left: 0, right: 0 };
  const left = lineLeft(l, p.align);
  return { left: left - (k === 0 ? p.hang : 0), right: left + l.width };
}

/** The top of the text inside the box, by the vertical anchor. */
function textTop(box: Box, s: BodySettings, textHeight: number): number {
  const room = box.h - s.insets.t - s.insets.b;
  return s.anchor === "ctr"
    ? s.insets.t + (room - textHeight) / 2
    : s.anchor === "b"
      ? s.insets.t + room - textHeight
      : s.insets.t;
}

/** The area the lines cover inside the box, `height` tall, from the top the whole text has by the vertical anchor. */
function coveredArea(
  laid: readonly LaidParagraph[],
  box: Box,
  s: BodySettings,
  textHeight: number,
  height: number,
): Box | null {
  const { columns } = s;
  const spans = laid.flatMap((p) => p.lines.map((_, k) => span(p, k)));
  if (spans.length === 0) return null;
  const left = Math.min(...spans.map((s) => s.left));
  const right = Math.max(...spans.map((s) => s.right));
  const top = textTop(box, s, textHeight);
  const x = columns > 1 ? s.insets.l : s.insets.l + left;
  const w = columns > 1 ? box.w - s.insets.l - s.insets.r : right - left;
  return {
    x: wholeEmu(x),
    y: wholeEmu(top),
    w: wholeEmu(Math.max(w, 0)),
    h: wholeEmu(height),
  };
}

/** Each line that holds words inside the box, one column: from its first word or its bullet to its last word, its line's top and height. */
function wordLines(
  laid: readonly LaidParagraph[],
  box: Box,
  s: BodySettings,
  textHeight: number,
): Box[] {
  const out: Box[] = [];
  let y = textTop(box, s, textHeight);
  for (const p of laid) {
    y += p.before;
    p.lines.forEach((l, k) => {
      const h = p.heights[k] ?? 0;
      const { left: start, right } = span(p, k);
      const left = k === 0 && p.hang > 0 ? start : start + l.lead;
      if (l.width > 0)
        out.push({
          x: wholeEmu(s.insets.l + left),
          y: wholeEmu(y),
          w: wholeEmu(right - left),
          h: wholeEmu(h),
        });
      y += h;
    });
    y += p.after;
  }
  return out;
}

/** The body at `at` laid out in `box`. */
export function layoutBody(
  body: TextBody,
  box: Box,
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  fonts: FontMetricsSource,
  options: LayoutOptions = {},
): BodyLayout {
  const { insets: margins, ...rest } = bodySettings(deck, slide, at, body);
  const s = inTextArea({ ...rest, insets: margins }, slide, at, box);
  if (box.w <= 0) return notComputed(box.h, "no box", []);
  const reason = settingsReason(s);
  if (reason !== null) return notComputed(box.h, reason, []);
  const shrink = s.autofit.kind === "shrink" ? s.autofit : null;
  const scale = options.scale ?? shrink?.fontScale ?? 100;
  const size = options.size === undefined ? {} : { size: options.size };
  const m: Measurer = { fonts, scale, faces: new Map(), ...size };
  const room = box.w - s.insets.l - s.insets.r;
  const column = (room - (s.columns - 1) * s.gap) / s.columns;
  const reduction = options.lnSpcReduction ?? shrink?.lnSpcReduction ?? 0;
  const r = paragraphs(m, deck, slide, at, body, { ...s, column, reduction });
  const faces = [...m.faces.values()];
  if (typeof r === "string") return notComputed(box.h, r, faces);
  const worded = throughWords(r.laid);
  const [textHeight, wordsHeight] = [heightOf(r.laid, s.columns), heightOf(worded, s.columns)];
  const grows = "cell" in at || s.autofit.kind === "grow";
  const pushed = shrink === null && (s.anchor === "ctr" || s.anchor === "b");
  const words = s.columns > 1 ? [] : wordLines(r.laid, box, s, textHeight);
  const tall = grows || pushed ? textHeight : wordsHeight;
  const metrics = r.approximate ? "approximate" : "measured";
  const past = tall + s.insets.t + s.insets.b > box.h * fitShare(metrics);
  // Words past a diamond's middle half run past nothing a viewer sees while its sides hold them: its box is their room.
  const held = past && s.autofit.kind === "none" && inShape(slide, at, box, words);
  const insets = held ? margins.t + margins.b : s.insets.t + s.insets.b;
  const needs = tall + insets;
  const count = (ps: readonly LaidParagraph[]): number => sum(ps.map((p) => p.lines.length));
  const blank = count(r.laid) - count(worded);
  const widest = Math.max(0, ...r.laid.flatMap((p) => p.lines.map((l) => l.start + l.width)));
  const vertical = status(needs, box.h, r.approximate, r.wider);
  const across = s.wrap === "none" ? status(widest, column, r.approximate, r.wider) : "fits";
  return {
    needs: wholeEmu(needs),
    has: box.h,
    lines: r.laid.map((p) => p.lines.length),
    counts: r.laid.map((p) => p.lines.map((l) => l.count)),
    heights: r.laid.map((p) => p.heights),
    spacing: r.laid.map((p) => [p.before, p.after] as const),
    widest: wholeEmu(widest),
    status: RANK[across] > RANK[vertical] ? across : vertical,
    blankEnd:
      blank === 0 || grows || pushed || shrink !== null
        ? null
        : { lines: blank, needs: wholeEmu(textHeight + insets) },
    metrics,
    wider: r.wider,
    tall: r.tall,
    faces,
    why: null,
    covered: coveredArea(worded, box, s, textHeight, wordsHeight),
    words,
    settings: s,
  };
}
