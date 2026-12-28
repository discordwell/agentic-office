// Kerning is not applied, which the 2% band of a measured fit covers. A face drawn with a substitute, a character
// the face has no advance for, and a run whose look is not computed make the fit approximate; only a substitute
// measured wider than its face says which way it errs.
import type { FaceAnswer, FontMetricsSource, FontRef, FontShown } from "@agentic-office/contracts";
import { effectiveRun, faceOf, masterOf, type TextAt } from "../pml/index.ts";
import type { DeckModel, ParagraphModel, RunModel, ParaProps, SlideModel } from "../pml/index.ts";
import { SINGLE_LINE_EM } from "./calibration.ts";
import { letterEm, parted, setsNarrower } from "./east-asian.ts";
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

/** Where a line may end: not here, at a space, after the character, or between it and the next of its word's letters. */
export type Break = "none" | "space" | "after" | "between" | "forced" | "tab";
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
  /** It holds East Asian letters, whose lines some faces and programs draw taller than SINGLE_LINE_EM. */
  readonly tall: boolean;
  /** Why the paragraph cannot be laid out: an equation. */
  readonly notComputed: string | null;
}
export interface Measurer {
  readonly fonts: FontMetricsSource;
  /** 100: no shrink; a body's stored fontScale otherwise. */
  readonly scale: number;
  /** The points each run and end mark is measured at, by its own, as `text N pt` writes them; absent: its own. */
  readonly size?: (pt: number, isEmpty: boolean) => number;
  readonly faces: Map<string, FontShown>;
}

/** Marks drawn over or under the letter before them: Hebrew's points, Arabic's vowels. */
const OVER = /\p{Mn}/u;
const BREAK_AFTER = new Set([0x2d, 0x2010, 0x2012, 0x2013, 0x2014, 0x2015]);

function breakOf(cp: number): Break {
  if (cp === 0x20) return "space";
  if (cp === 0x09) return "tab";
  return BREAK_AFTER.has(cp) ? "after" : "none";
}

interface RunFace {
  readonly answer: FaceAnswer;
  readonly name: string;
  readonly bold: boolean;
  readonly italic: boolean;
  readonly sizeEmu: number;
  readonly caps: "none" | "small" | "all";
  readonly approximate: boolean;
  /** Its widths are approximate, and which way they err is not known. */
  readonly unsure: boolean;
}

/** A run's face; `eastern`: its letters are all East Asian ones, which that face does not draw; `isEmpty`: it is the end mark of a paragraph with nothing in it. */
function runFace(m: Measurer, run: ReturnType<typeof effectiveRun>, eastern = false, isEmpty = false): RunFace {
  const answer = m.fonts.face(run.face, run.bold, run.italic, null);
  if (!eastern) m.faces.set(run.face, { name: run.face, drawnWith: answer.drawnWith, status: answer.status });
  const sub = !eastern && answer.status === "substitute";
  const notComputed = !eastern && run.notComputed.length > 0;
  return {
    answer,
    name: run.face,
    bold: run.bold,
    italic: run.italic,
    sizeEmu: ((m.size?.(run.sizePt, isEmpty) ?? run.sizePt) * EMU_PER_PT * m.scale) / 100,
    caps: run.caps,
    approximate: notComputed || sub,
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

/** A run's characters after those of the runs before it, `said` the letter of each; whether its face lacks one. */
function glyphsOf(f: RunFace, text: string, spc: number, out: Glyph[], said: string[]): boolean {
  let missing = false;
  const lh = singleLine(f.sizeEmu);
  for (const ch of text) {
    const lower = ch !== ch.toUpperCase();
    const shown = f.caps === "none" ? ch : ch.toUpperCase();
    const size = f.caps === "small" && lower ? f.sizeEmu * SMALL_CAPS : f.sizeEmu;
    for (const c of shown) {
      const cp = c.codePointAt(0) ?? 0x20;
      const a = cp === 0x09 || OVER.test(c) ? { w: 0, missing: false } : advance(f, cp, size);
      missing ||= a.missing;
      out.push({ w: a.w + spc * 127, lh, brk: breakOf(cp) });
      said.push(c);
    }
  }
  return missing;
}

/** Whether a text's letters are all East Asian ones, spaces aside, and it has some. */
const isEastern = (text: string): boolean => {
  const letters = Array.from(text).filter((c) => c.trim() !== "");
  return letters.length > 0 && letters.every((c) => letterEm(c) !== null);
};

/** Whether the run's East Asian face, its own or its theme's, sets letters narrower than they are measured. */
function narrower(deck: DeckModel, slide: SlideModel, own: FontRef | undefined, latin: FontRef): boolean {
  const theme = masterOf(deck, slide)?.theme;
  if (theme === undefined) return false;
  return setsNarrower(faceOf(own ?? { theme: "theme" in latin ? latin.theme : "minor", script: "ea" }, theme));
}

/**
 * What a run's text shows: of a slide number's field the number itself, as a program may store any words in it that no
 * viewer shows, LibreOffice "<number>".
 */
function shownText(deck: DeckModel, slide: SlideModel, r: Extract<RunModel, { readonly text: string }>): string {
  const n = r.kind === "field" && r.type === "slidenum" ? deck.slides.indexOf(slide) + 1 : 0;
  return n === 0 ? r.text : String(n);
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
  const said: string[] = [];
  let approximate = false;
  let unsure = false;
  let tall = false;
  let plain = false;
  let first: RunFace | null = null;
  for (const [j, r] of p.runs.entries()) {
    if (r.kind === "math") return notComputed(m, deck, slide, at, p, index, "an equation");
    const run = effectiveRun(deck, slide, at, index, j);
    const text = r.kind === "break" ? "" : shownText(deck, slide, r);
    const eastern = isEastern(text);
    const f = runFace(m, run, eastern);
    first ??= f;
    approximate ||= f.approximate;
    unsure ||= f.unsure;
    if (r.kind === "break") {
      glyphs.push({ w: 0, lh: singleLine(f.sizeEmu), brk: "forced" });
      said.push("\n");
      continue;
    }
    // A character the face has no advance for takes the fallback's, which may be narrower.
    const missing = glyphsOf(f, text, r.props.spacing ?? 0, glyphs, said);
    approximate ||= missing;
    unsure ||= missing;
    plain ||= !eastern;
    if (!eastern && !Array.from(text).some((c) => letterEm(c) !== null)) continue;
    tall = true;
    approximate ||= narrower(deck, slide, r.props.ea, run.fontRef);
  }
  const end = runFace(m, effectiveRun(deck, slide, at, index, p.runs.length), tall && !plain, p.runs.length === 0);
  const lead = first ?? end;
  approximate ||= end.approximate;
  unsure ||= end.unsure;
  return {
    glyphs: parted(glyphs, said),
    emptyLh: singleLine(end.sizeEmu),
    firstSizePt: lead.sizeEmu / EMU_PER_PT,
    firstFace: lead.name,
    approximate,
    wider: approximate && !unsure,
    tall,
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
    tall: false,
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
