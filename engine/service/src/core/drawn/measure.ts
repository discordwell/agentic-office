// The height a Word paragraph needs, measured as core/fit measures a slide's lines: each character's advance in its
// run's face and size from pack 1's metrics, lines broken greedily at spaces and after hyphens (fit/lines.ts), a line
// as tall as its tallest face's single line, then the paragraph's line spacing and its space before, and its space
// after where another paragraph follows: the last one's is blank space below the words, which a box may cut.
import { fallbackMetrics, packMetrics } from "../fit/index.ts";
import { breakLines } from "../fit/lines.ts";
import type { Glyph } from "../fit/measure.ts";
import {
  effectiveProps,
  mergePara,
  styleChain,
  styleParaProps,
  type ParaProps,
  type RunProps,
  type StyleSheet,
} from "../styles/index.ts";
import type { Piece, WBlock, WPara } from "../wml/index.ts";

const METRICS = packMetrics();
const EMU_PER_PT = 12_700;
const EMU_PER_TWIP = 635;
/** What Word draws a run in when no style names a face or a size (ops/column-needs.ts). */
const FACE = "Times New Roman";
const POINTS = 10;
const BREAK_AFTER = new Set([0x2d, 0x2010, 0x2012, 0x2013, 0x2014, 0x2015]);
/** A Chinese, Japanese or Korean letter, an em wide in any of their faces; a line may break on either side of it. */
const WIDE = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\u3000-\u303f\uff01-\uff60]/u;
/** What starts no line: it stays with the letter before it. */
const CLOSES = /[\p{Pe}\p{Pf}、。，．：；！？ー々]/u;
/**
 * Word sets a single line at the larger of a face's Windows ascent plus descent and its hhea ascent, descent and line
 * gap (inferred: Calibri 1.221 em, Arial and Times New Roman 1.150). The pack's table holds the Windows pair, so the
 * line gap of the faces where it decides is here, in units of a 2048 em, as their clones share it.
 */
const LINE_GAP: Readonly<Record<string, number>> = {
  arial: 67,
  "liberation sans": 67,
  "times new roman": 87,
  "liberation serif": 87,
};

/** A height in points, how many lines it holds, and whether a face was measured through a substitute. */
export interface Needs {
  readonly pt: number;
  readonly lines: number;
  readonly approximate: boolean;
}

/** The same, with every line break by the widths measured: `guessed` where those are not the face's own. */
export interface Laid extends Needs {
  readonly guessed: boolean;
}

/** A character of a line, and what of it was measured through another face: its width, or its height alone. */
interface Made {
  readonly g: Glyph;
  readonly wide: boolean;
  readonly approximate: boolean;
  readonly guessed: boolean;
}

type Char = readonly [string, RunProps];

/** The characters a reader sees: deleted, moved-away and hidden text left out, a line break as "\n". */
function* visible(pieces: readonly Piece[]): Generator<Char> {
  for (const p of pieces) {
    if (p.k === "text") {
      const gone = p.revs.some((r) => r.kind === "del" || r.kind === "moveFrom");
      if (!gone && p.props.vanish !== true) for (const ch of p.text) yield [ch, p.props];
    } else if (p.k === "tab") yield ["\t", p.props];
    else if (p.k === "break") yield ["\n", p.props];
    else if (p.k === "field") yield* visible(p.result);
    else if (p.k === "link" || p.k === "control") yield* visible(p.children);
  }
}

/** The words a run of blocks shows, a paragraph a line. */
export const wordsIn = (blocks: readonly WBlock[]): string =>
  blocks
    .flatMap((b) => (b.k === "p" ? [[...visible(b.pieces)].map(([ch]) => ch).join("")] : []))
    .join("\n");

const sizeOf = (props: RunProps): number => {
  const half = Number(props.sz);
  return Number.isFinite(half) && half > 0 ? half / 2 : POINTS;
};

/** A character as a glyph in EMU. */
function glyphOf([ch, props]: Char): Made {
  const face = props.font ?? FACE;
  const [bold, italic] = [props.b === true, props.i === true];
  const answer = METRICS.face(face, bold, italic, null);
  const cp = ch.codePointAt(0) ?? 0x20;
  const own = answer.metrics.advance(cp) !== null;
  const m = own ? answer.metrics : fallbackMetrics(face, bold, italic);
  const em = sizeOf(props) * EMU_PER_PT;
  const gap =
    answer.status === "substitute" ? 0 : (LINE_GAP[face.trim().toLowerCase()] ?? 0) / 2048;
  const lh = ((m.winAscent + m.winDescent) / m.unitsPerEm + gap) * em;
  const wide = WIDE.test(ch);
  const guessed = !wide && (!own || answer.status === "substitute");
  const approximate = guessed || wide || !answer.heightsEqual;
  if (ch === "\n") return { g: { w: 0, lh, brk: "forced" }, wide, approximate, guessed };
  if (wide) return { g: { w: em, lh, brk: "none" }, wide, approximate, guessed };
  const w = ((m.advance(cp) ?? m.unitsPerEm / 2) / m.unitsPerEm) * em;
  const brk = cp === 0x20 ? "space" : ch === "\t" ? "tab" : BREAK_AFTER.has(cp) ? "after" : "none";
  return { g: { w, lh, brk }, wide, approximate, guessed };
}

/** A paragraph's characters, a break let after each that stands beside an East Asian letter. */
function glyphsOf(para: WPara): Made[] {
  const chars = [...visible(para.pieces)];
  const made = chars.map(glyphOf);
  return made.map((m, k) => {
    const next = made[k + 1];
    const parts = m.g.brk === "none" && next !== undefined && (m.wide || next.wide) && !CLOSES.test(chars[k + 1]?.[0] ?? "");
    return parts && next.g.brk === "none" ? { ...m, g: { ...m.g, brk: "after" } } : m;
  });
}

const SPACE = glyphOf([" ", {}]);

/** One line's height after the paragraph's line spacing, in EMU. */
function spaced(single: number, p: ParaProps): number {
  const line = p.line ?? 240;
  if (p.lineRule === "exact") return (line / 20) * EMU_PER_PT;
  if (p.lineRule === "atLeast") return Math.max(single, (line / 20) * EMU_PER_PT);
  return (single * line) / 240;
}

/** A paragraph's height to the foot of its last line, and the space after it. */
interface Measured extends Laid {
  readonly after: number;
}

/**
 * A paragraph's height in a column `width` points wide, with these properties; `wrap` false counts only the lines its
 * breaks make, which hold whatever the faces' widths.
 */
function paragraph(
  sheet: StyleSheet,
  para: WPara,
  p: ParaProps,
  width: number,
  wrap: boolean,
): Measured {
  const made = glyphsOf(para);
  // An empty paragraph is as tall as its mark, whose own run properties stand over its style's.
  const markProps = effectiveProps(
    sheet,
    para.styleId ?? sheet.defaultParagraph,
    null,
    para.markProps,
  );
  const mark = glyphOf([" ", markProps]).g.lh;
  const left = (p.left ?? 0) * EMU_PER_TWIP;
  const lines = breakLines(
    made.map((x) => x.g),
    {
      first: left + (p.first ?? 0) * EMU_PER_TWIP,
      rest: left,
      column: width * EMU_PER_PT - (p.right ?? 0) * EMU_PER_TWIP,
      wrap,
      emptyLh: mark,
    },
  );
  const tall = lines.reduce((h, l) => h + spaced(l.lh, p), 0) / EMU_PER_PT;
  return {
    pt: tall + (p.before ?? 0) / 20,
    after: (p.after ?? 0) / 20,
    lines: lines.length,
    approximate: made.some((x) => x.approximate),
    guessed: made.some((x) => x.guessed),
  };
}

/** A paragraph's properties by its style and its own, with a table style's under its style's when `table` names one. */
function propsOf(sheet: StyleSheet, para: WPara, table: string | null | undefined): ParaProps {
  if (table === undefined) return mergePara(styleParaProps(sheet, para.styleId), para.para);
  const under = styleChain(sheet, table ?? sheet.defaultTable).reduce(
    (acc, s) => mergePara(acc, s.para),
    sheet.paraDefaults,
  );
  const styled = styleChain(sheet, para.styleId ?? sheet.defaultParagraph).reduce(
    (acc, s) => mergePara(acc, s.para),
    under,
  );
  return mergePara(styled, para.para);
}

/**
 * A run of blocks laid out `width` points wide: its paragraphs one under another. A table's paragraphs are read with
 * and without its style's spacing, whose weight against the paragraph style's Word decides, and the less is taken.
 * Null when a block is not a paragraph (a table inside, a content control), which this does not lay out. `wrap` false
 * counts only the lines its breaks make.
 */
export function blocksLaid(
  sheet: StyleSheet,
  blocks: readonly WBlock[],
  width: number,
  table?: string | null,
  wrap = true,
): Laid | null {
  const paras = blocks.flatMap((b) => (b.k === "p" ? [b] : []));
  if (paras.length !== blocks.length || width <= 0) return null;
  const sum = (styles: string | null | undefined): Laid => {
    const ns = paras.map((p) => paragraph(sheet, p, propsOf(sheet, p, styles), width, wrap));
    return {
      pt: ns.reduce((h, n, k) => h + n.pt + (k < ns.length - 1 ? n.after : 0), 0),
      lines: ns.reduce((k, n) => k + n.lines, 0),
      approximate: ns.some((n) => n.approximate),
      guessed: ns.some((n) => n.guessed),
    };
  };
  const own = sum(undefined);
  if (table === undefined) return own;
  const styled = sum(table);
  return styled.pt < own.pt ? styled : own;
}

/** What they need at least: a run in a face whose widths are not known counts only the lines its breaks make. */
export function blocksNeed(
  sheet: StyleSheet,
  blocks: readonly WBlock[],
  width: number,
  table?: string | null,
): Needs | null {
  const laid = blocksLaid(sheet, blocks, width, table);
  return laid?.guessed === true ? blocksLaid(sheet, blocks, width, table, false) : laid;
}

/** The widest of their words, which no line narrower holds whole, and the mean width of a letter, in points. */
export function lettersOf(blocks: readonly WBlock[]): { readonly word: number; readonly letter: number } {
  let [word, open, sum, count] = [0, 0, 0, 0];
  for (const { g } of blocks.flatMap((b) => (b.k === "p" ? [...glyphsOf(b), SPACE] : []))) {
    const seen = g.brk === "none" || g.brk === "after";
    open += seen ? g.w : 0;
    word = Math.max(word, open);
    if (g.brk !== "none") open = 0;
    if (seen) [sum, count] = [sum + g.w, count + 1];
  }
  return { word: word / EMU_PER_PT, letter: count === 0 ? 0 : sum / count / EMU_PER_PT };
}
