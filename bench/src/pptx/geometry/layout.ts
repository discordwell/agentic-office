// A text body laid out in its box (the bench's own code): the room is the box less its insets, split by columns;
// each paragraph's first line starts at marL with a bullet, else at marL plus indent; the height is each line's
// height times the line spacing, less lnSpcReduction, plus each paragraph's space before and after and the insets.
// A shrink body is laid out at its stored scale. A body in a face the metric table does not hold is approximate,
// and never `overflows`.
import type { DeckRead, ParagraphRead, SlideRead, Spacing } from "../reader/index.ts";
import {
  effectiveBody,
  effectivePara,
  effectiveRun,
  type EffectiveBody,
  type EffectivePara,
  type GBox,
  type TextAt,
} from "../inherit/index.ts";
import { breakLines, EMU_PER_PT, type MeasuredRun } from "./lines.ts";
import { faceFor, fallback } from "./metrics.ts";

export type FitStatus = "fits" | "may_overflow" | "overflows" | "not_computed";

export interface BodyLayout {
  /** The height the text needs with its insets, EMU (its width for a body that does not wrap). */
  readonly needs: number;
  readonly has: number;
  /** The text's own height inside the insets, EMU. */
  readonly textHeight: number;
  /** Lines per paragraph. */
  readonly lines: readonly number[];
  readonly widest: number;
  readonly status: FitStatus;
  readonly metrics: "measured" | "approximate";
  /** Each face named and what measured it. */
  readonly faces: readonly {
    readonly font: string;
    readonly drawnWith: string;
    readonly substitute: boolean;
  }[];
  readonly why: string | null;
  readonly body: EffectiveBody | null;
}

/** Hebrew, Arabic, Syriac, Thaana and the East Asian blocks: shaping and per-script metrics this layout lacks. */
const SCRIPTS = /[֐-޿฀-๿ᄀ-ᇿ⺀-鿿가-힯豈-﫿＀-￯]/u;

const spacingEmu = (s: Spacing, base: number): number =>
  "pct" in s ? (s.pct / 100) * base : s.pts * EMU_PER_PT;

interface Para {
  readonly height: number;
  readonly lines: number;
  readonly widest: number;
  readonly approximate: boolean;
}

function runsOf(
  deck: DeckRead,
  slide: SlideRead,
  at: TextAt,
  i: number,
  p: ParagraphRead,
  scale: number,
  seen: Map<string, { drawnWith: string; substitute: boolean }>,
): { runs: MeasuredRun[]; approximate: boolean; size: number } {
  let approximate = false;
  let size = 0;
  const runs: MeasuredRun[] = [];
  const measure = (r: number, text: string, brk: boolean, spacing: number): void => {
    const look = effectiveRun(deck, slide, at, i, r);
    if (look === null) return;
    const answer = faceFor(look.face, look.bold, look.italic);
    seen.set(look.face, {
      drawnWith: answer.drawnWith,
      substitute: answer.status === "substitute",
    });
    if (answer.status === "substitute" || look.notComputed.length > 0) approximate = true;
    size = Math.max(size, look.sizePt * scale);
    runs.push({
      text,
      face: answer.face,
      fallback: fallback(look.face, look.bold, look.italic),
      sizePt: look.sizePt * scale,
      caps: look.caps,
      spacing,
      brk,
    });
  };
  p.runs.forEach((r, ri) => {
    if (r.kind === "math") return;
    measure(ri, r.kind === "break" ? "" : r.text, r.kind === "break", r.props.spacing ?? 0);
  });
  if (runs.length === 0) measure(-1, "", false, 0);
  return { runs, approximate, size };
}

function bulletWidth(para: EffectivePara, runs: readonly MeasuredRun[]): number {
  const first = runs[0];
  if (para.bullet.kind === "none" || first === undefined) return 0;
  const glyph =
    para.bullet.kind === "char" ? para.bullet.char : para.bullet.kind === "auto" ? "10." : "■";
  const face =
    para.bullet.kind === "char" && para.bullet.font !== null
      ? faceFor(para.bullet.font, false, false).face
      : first.face;
  return Array.from(glyph).reduce(
    (w, ch) =>
      w +
      (((face.advance(ch.codePointAt(0) ?? 32) ?? face.unitsPerEm / 2) * first.sizePt) /
        face.unitsPerEm) *
        EMU_PER_PT,
    0,
  );
}

function layoutPara(
  deck: DeckRead,
  slide: SlideRead,
  at: TextAt,
  i: number,
  p: ParagraphRead,
  room: number,
  body: EffectiveBody,
  seen: Map<string, { drawnWith: string; substitute: boolean }>,
): Para {
  const para = effectivePara(deck, slide, at, i);
  const scale = body.autofit.kind === "shrink" ? (body.autofit.fontScale ?? 100) / 100 : 1;
  const reduction = body.autofit.kind === "shrink" ? (body.autofit.lnSpcReduction ?? 0) : 0;
  const { runs, approximate, size } = runsOf(deck, slide, at, i, p, scale, seen);
  if (para === null) return { height: 0, lines: 0, widest: 0, approximate };
  const hasText = runs.some((r) => r.text.trim() !== "");
  const bullet = hasText ? bulletWidth(para, runs) : 0;
  const start =
    bullet > 0 ? Math.max(para.marL, para.marL + para.indent + bullet) : para.marL + para.indent;
  const wrap = body.wrap === "square";
  const firstW = wrap ? room - start : Infinity;
  const otherW = wrap ? room - para.marL : Infinity;
  const fallbackH =
    runs[0] === undefined
      ? 0
      : ((size * (runs[0].face.winAscent + runs[0].face.winDescent)) / runs[0].face.unitsPerEm) *
        EMU_PER_PT;
  const broken = breakLines(runs, firstW, otherW, fallbackH);
  const spaced = broken.lines.map((l) =>
    "pct" in para.lineSpacing
      ? (l.height * Math.max(0, para.lineSpacing.pct - reduction)) / 100
      : para.lineSpacing.pts * EMU_PER_PT,
  );
  const firstH = broken.lines[0]?.height ?? fallbackH;
  const height =
    spaced.reduce((a, b) => a + b, 0) +
    spacingEmu(para.before, firstH) +
    spacingEmu(para.after, firstH);
  const widest = broken.lines.reduce(
    (m, l, k) => Math.max(m, l.width + (k === 0 ? start : para.marL)),
    0,
  );
  return {
    height,
    lines: broken.lines.length,
    widest,
    approximate: approximate || broken.approximate,
  };
}

function notComputed(body: EffectiveBody, text: string): string | null {
  if (body.vert !== "horz") return "vertical text";
  if (body.warp !== null) return "WordArt";
  if (SCRIPTS.test(text)) return "right-to-left or East Asian text";
  return null;
}

function status(needs: number, has: number, approximate: boolean): FitStatus {
  if (approximate) return needs < has * 0.85 ? "fits" : "may_overflow";
  if (needs < has * 0.98) return "fits";
  return needs <= has * 1.02 ? "may_overflow" : "overflows";
}

/** The body at `at` laid out in `box`, the piece's or the cell's box on the slide. */
export function layoutBody(
  deck: DeckRead,
  slide: SlideRead,
  at: TextAt,
  box: GBox | null,
  paragraphs: readonly ParagraphRead[],
): BodyLayout {
  const body = effectiveBody(deck, slide, at);
  const text = paragraphs
    .map((p) => p.runs.map((r) => ("text" in r ? r.text : "")).join(""))
    .join("\n");
  const empty = {
    needs: 0,
    has: box?.h ?? 0,
    textHeight: 0,
    lines: [],
    widest: 0,
    metrics: "measured" as const,
    faces: [],
    body,
  };
  if (box === null || body === null) return { ...empty, status: "not_computed", why: "no box" };
  const why = notComputed(body, text);
  if (why !== null) return { ...empty, status: "not_computed", why };
  const cols = Math.max(1, body.numCol);
  const room = (box.w - body.lIns - body.rIns - body.spcCol * (cols - 1)) / cols;
  const seen = new Map<string, { drawnWith: string; substitute: boolean }>();
  const laid = paragraphs.map((p, i) => layoutPara(deck, slide, at, i, p, room, body, seen));
  const textHeight = laid.reduce((a, p) => a + p.height, 0) / cols;
  const widest = laid.reduce((m, p) => Math.max(m, p.widest), 0);
  const approximate = laid.some((p) => p.approximate);
  const tall = { needs: textHeight + body.tIns + body.bIns, has: box.h };
  const wide = { needs: widest + body.lIns + body.rIns, has: box.w };
  const worse =
    body.wrap === "none" && wide.needs / Math.max(1, wide.has) > tall.needs / Math.max(1, tall.has)
      ? wide
      : tall;
  return {
    needs: worse.needs,
    has: worse.has,
    textHeight,
    lines: laid.map((p) => p.lines),
    widest,
    status: status(worse.needs, worse.has, approximate),
    metrics: approximate ? "approximate" : "measured",
    faces: [...seen].map(([font, f]) => ({
      font,
      drawnWith: f.drawnWith,
      substitute: f.substitute,
    })),
    why: null,
    body,
  };
}
