// Kerning is not applied, which the 2% band of a measured fit covers. A face drawn with a substitute, a character
// the face has no advance for, and a run whose look is not computed make the fit approximate; only a substitute
// measured wider than its face says which way it errs.
import type { FaceAnswer, FontMetricsSource, FontShown } from "@agentic-office/contracts";
import { effectiveRun, faceOf, masterOf, type TextAt } from "../pml/index.ts";
import type { DeckModel, ParagraphModel, ParaProps, RunProps, SlideModel } from "../pml/index.ts";
import { SINGLE_LINE_EM } from "./calibration.ts";
import { fallbackMetrics, measuredWider } from "./fonts.ts";

const EMU_PER_PT = 12_700;
/** Small capitals draw a lower-case letter as a capital at this share of the size (inferred). */
const SMALL_CAPS = 0.8;
/**
 * PowerPoint's master unit, 1/576 in. It draws each character at an advance rounded to one, then adds the run's
 * spacing: in its PDF exports every advance is a multiple of 1/8 pt plus the spacing.
 */
export const MASTER_UNIT: number = 914_400 / 576;
const toMaster = (emu: number): number => Math.round(emu / MASTER_UNIT) * MASTER_UNIT;

export type Break = "none" | "space" | "after" | "forced" | "tab";
export interface Glyph {
  readonly w: number;
  /** The line height this character asks for at single spacing, in EMU. */
  readonly lh: number;
  readonly brk: Break;
}
export interface MeasuredParagraph {
  readonly glyphs: readonly Glyph[];
  /** The single-spacing line height of an empty line here: the end mark's. */
  readonly emptyLh: number;
  /** The first run's size in points after the scale, for the bullet. */
  readonly firstSizePt: number;
  readonly firstFace: string;
  readonly approximate: boolean;
  /** Approximate only through substitutes measured wider than their faces: the faces take no more lines. */
  readonly wider: boolean;
  /** Why the paragraph cannot be laid out: an equation, right-to-left or East Asian text. */
  readonly notComputed: string | null;
}
export interface Measurer {
  readonly fonts: FontMetricsSource;
  /** 100: no shrink; a body's stored fontScale otherwise. */
  readonly scale: number;
  /** Points every run and end mark is measured at, as `text N pt` writes them; absent: each one's own. */
  readonly size?: number;
  readonly faces: Map<string, FontShown>;
}

const RTL = /[֐-ࣿיִ-﷿ﹰ-﻿]/u;
const EAST_ASIAN = /[ᄀ-ᇿ⺀-꓏가-힯豈-﫿＀-￯]/u;
const BREAK_AFTER = new Set([0x2d, 0x2010, 0x2012, 0x2013, 0x2014, 0x2015]);

function breakOf(cp: number): Break {
  if (cp === 0x20) return "space";
  if (cp === 0x09) return "tab";
  return BREAK_AFTER.has(cp) ? "after" : "none";
}

/** Character spacing in hundredths of a point: the run's own, else its paragraph's default run. */
function spacingOf(props: RunProps, p: ParagraphModel): number {
  return props.spacing ?? p.props.defRun?.spacing ?? 0;
}

interface RunFace {
  readonly answer: FaceAnswer;
  readonly name: string;
  readonly bold: boolean;
  readonly italic: boolean;
  readonly sizeEmu: number;
  readonly caps: "none" | "small" | "all";
  readonly notComputed: boolean;
  /** Its widths are approximate, and which way they err is not known. */
  readonly unsure: boolean;
}

function runFace(m: Measurer, run: ReturnType<typeof effectiveRun>): RunFace {
  const answer = m.fonts.face(run.face, run.bold, run.italic, null);
  m.faces.set(run.face, { name: run.face, drawnWith: answer.drawnWith, status: answer.status });
  const sub = answer.status === "substitute";
  const notComputed = run.notComputed.length > 0;
  return {
    answer,
    name: run.face,
    bold: run.bold,
    italic: run.italic,
    sizeEmu: ((m.size ?? run.sizePt) * EMU_PER_PT * m.scale) / 100,
    caps: run.caps,
    notComputed,
    unsure:
      notComputed || (sub && !measuredWider(run.face, run.bold, run.italic, answer.drawnWith)),
  };
}

/** The single-spacing line height at a size, the same for every face (calibration.ts). */
export function singleLine(sizeEmu: number): number {
  return sizeEmu * SINGLE_LINE_EM;
}

interface Advance {
  readonly w: number;
  readonly missing: boolean;
}

function advance(f: RunFace, cp: number, size: number): Advance {
  // A no-break space is drawn as wide as a space: a face that has no glyph for it takes its space's advance.
  const own = f.answer.metrics.advance(cp) ?? (cp === 0xa0 ? f.answer.metrics.advance(0x20) : null);
  if (own !== null)
    return { w: toMaster((own / f.answer.metrics.unitsPerEm) * size), missing: false };
  const fb = fallbackMetrics(f.name, f.bold, f.italic);
  const w = fb.advance(cp) ?? fb.unitsPerEm / 2;
  return { w: toMaster((w / fb.unitsPerEm) * size), missing: true };
}

function glyphsOf(f: RunFace, text: string, spc: number, out: Glyph[]): boolean {
  let missing = false;
  const lh = singleLine(f.sizeEmu);
  for (const ch of text) {
    const lower = ch !== ch.toUpperCase();
    const shown = f.caps === "none" ? ch : ch.toUpperCase();
    const size = f.caps === "small" && lower ? f.sizeEmu * SMALL_CAPS : f.sizeEmu;
    for (const c of shown) {
      const cp = c.codePointAt(0) ?? 0x20;
      const a = cp === 0x09 ? { w: 0, missing: false } : advance(f, cp, size);
      missing ||= a.missing;
      out.push({ w: a.w + spc * 127, lh, brk: breakOf(cp) });
    }
  }
  return missing;
}

/** The characters of paragraph `index` of the body at `at`. */
export function measureParagraph(
  m: Measurer,
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  p: ParagraphModel,
  index: number,
): MeasuredParagraph {
  const glyphs: Glyph[] = [];
  let approximate = false;
  let unsure = false;
  let first: RunFace | null = null;
  for (const [j, r] of p.runs.entries()) {
    if (r.kind === "math") return notComputed(m, deck, slide, at, p, index, "an equation");
    const f = runFace(m, effectiveRun(deck, slide, at, index, j));
    first ??= f;
    approximate ||= f.answer.status === "substitute" || f.notComputed;
    unsure ||= f.unsure;
    if (r.kind === "break") {
      glyphs.push({ w: 0, lh: singleLine(f.sizeEmu), brk: "forced" });
      continue;
    }
    if (RTL.test(r.text)) return notComputed(m, deck, slide, at, p, index, "right-to-left text");
    if (EAST_ASIAN.test(r.text))
      return notComputed(m, deck, slide, at, p, index, "East Asian text");
    // A character the face has no advance for takes the fallback's, which may be narrower.
    const missing = glyphsOf(f, r.text, spacingOf(r.props, p), glyphs);
    approximate ||= missing;
    unsure ||= missing;
  }
  const end = runFace(m, effectiveRun(deck, slide, at, index, p.runs.length));
  const lead = first ?? end;
  approximate ||= end.answer.status === "substitute";
  unsure ||= end.unsure;
  return {
    glyphs,
    emptyLh: singleLine(end.sizeEmu),
    firstSizePt: lead.sizeEmu / EMU_PER_PT,
    firstFace: lead.name,
    approximate,
    wider: approximate && !unsure,
    notComputed: null,
  };
}

function notComputed(
  m: Measurer,
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  p: ParagraphModel,
  index: number,
  why: string,
): MeasuredParagraph {
  const end = runFace(m, effectiveRun(deck, slide, at, index, p.runs.length));
  return {
    glyphs: [],
    emptyLh: singleLine(end.sizeEmu),
    firstSizePt: end.sizeEmu / EMU_PER_PT,
    firstFace: end.name,
    approximate: true,
    wider: false,
    notComputed: why,
  };
}

/** The width of a bullet or number in front of a paragraph (inferred: a number is measured as "8." and so on). */
export function bulletWidth(
  m: Measurer,
  deck: DeckModel,
  slide: SlideModel,
  bullet: ParaProps["bullet"],
  para: MeasuredParagraph,
): number {
  const sizeEmu = para.firstSizePt * EMU_PER_PT;
  if (bullet === undefined || bullet.kind === "none") return 0;
  if (bullet.kind === "picture") return sizeEmu;
  const theme = masterOf(deck, slide)?.theme ?? null;
  const face =
    bullet.kind === "char" && bullet.font !== null && theme !== null
      ? faceOf(bullet.font, theme)
      : para.firstFace;
  const text = bullet.kind === "char" ? bullet.char : "8.";
  const answer = m.fonts.face(face, false, false, null);
  let w = 0;
  for (const c of text) {
    const cp = c.codePointAt(0) ?? 0x20;
    const own = answer.metrics.advance(cp);
    // A symbol font's private-use bullet has no advance in any pack face: half an em stands in (inferred).
    w += ((own ?? answer.metrics.unitsPerEm / 2) / answer.metrics.unitsPerEm) * sizeEmu;
  }
  return w;
}
