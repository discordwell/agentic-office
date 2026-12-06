// The bench's own line breaker (written from the definitions, not from core/fit): runs measured by the sum of
// advances times the size over units per em, capitals measured for caps="all" and spc added per character, no kerning;
// lines broken greedily after spaces, hyphens and dashes, a word longer than a line broken between characters, a:br
// forcing a line, and a trailing space hanging past the line's end.
import type { Face } from "./metrics.ts";

export const EMU_PER_PT = 12_700;

/** A run ready to measure: its text, its face, its size in points after any shrink scale. */
export interface MeasuredRun {
  readonly text: string;
  readonly face: Face;
  readonly fallback: Face;
  readonly sizePt: number;
  readonly caps: "none" | "small" | "all";
  /** a:rPr spc, in hundredths of a point per character. */
  readonly spacing: number;
  /** a:br: the line ends here. */
  readonly brk: boolean;
}

interface Char {
  readonly ch: string;
  readonly w: number;
  readonly h: number;
  readonly brk: boolean;
}

export interface LineBox {
  /** Width without trailing spaces, EMU. */
  readonly width: number;
  /** The largest size on the line times the face's Windows line height, EMU, before line spacing. */
  readonly height: number;
}

export interface Broken {
  readonly lines: readonly LineBox[];
  /** A character had no advance in its face and took its class fallback's. */
  readonly approximate: boolean;
}

const BREAK_AFTER = new Set([" ", "-", "–", "—"]);

function heightOf(face: Face, sizePt: number): number {
  return ((sizePt * (face.winAscent + face.winDescent)) / face.unitsPerEm) * EMU_PER_PT;
}

function chars(runs: readonly MeasuredRun[]): { chars: Char[]; approximate: boolean } {
  let approximate = false;
  const out: Char[] = [];
  for (const r of runs) {
    const h = heightOf(r.face, r.sizePt);
    if (r.brk) {
      out.push({ ch: "\n", w: 0, h, brk: true });
      continue;
    }
    const text = r.caps === "all" ? r.text.toUpperCase() : r.text;
    for (const ch of text) {
      const small = r.caps === "small" && ch !== ch.toUpperCase();
      const cp = (small ? ch.toUpperCase() : ch).codePointAt(0) ?? 32;
      let adv = r.face.advance(cp);
      let face = r.face;
      if (adv === null) {
        approximate = true;
        face = r.fallback;
        adv = face.advance(cp) ?? face.unitsPerEm / 2;
      }
      const size = small ? r.sizePt * 0.8 : r.sizePt;
      out.push({
        ch,
        w: ((adv * size) / face.unitsPerEm) * EMU_PER_PT + (r.spacing / 100) * EMU_PER_PT,
        h,
        brk: false,
      });
    }
  }
  return { chars: out, approximate };
}

/** Segments that end at a break opportunity: after a space, a hyphen or a dash, or at a forced break. */
function segments(list: readonly Char[]): Char[][] {
  const out: Char[][] = [];
  let cur: Char[] = [];
  for (const c of list) {
    if (c.brk) {
      if (cur.length > 0) out.push(cur);
      out.push([c]);
      cur = [];
      continue;
    }
    cur.push(c);
    if (BREAK_AFTER.has(c.ch)) {
      out.push(cur);
      cur = [];
    }
  }
  if (cur.length > 0) out.push(cur);
  return out;
}

const sum = (cs: readonly Char[]): number => cs.reduce((n, c) => n + c.w, 0);
const trailing = (cs: readonly Char[]): number => {
  let w = 0;
  for (let i = cs.length - 1; i >= 0 && cs[i]?.ch === " "; i--) w += cs[i]?.w ?? 0;
  return w;
};

/** Lines of one paragraph. `first` and `other` are the text widths of its first and later lines; Infinity for no wrap. */
export function breakLines(
  runs: readonly MeasuredRun[],
  first: number,
  other: number,
  fallbackHeight: number,
): Broken {
  const { chars: list, approximate } = chars(runs);
  const lines: LineBox[] = [];
  let line: Char[] = [];
  let limit = first;
  const close = (): void => {
    const h = line.reduce((m, c) => Math.max(m, c.h), 0);
    lines.push({ width: sum(line) - trailing(line), height: h > 0 ? h : fallbackHeight });
    line = [];
    limit = other;
  };
  for (const seg of segments(list)) {
    if (seg[0]?.brk === true) {
      line.push(seg[0]);
      close();
      continue;
    }
    const w = sum(seg) - trailing(seg);
    if (line.length > 0 && sum(line) + w > limit + 0.5) close();
    if (sum(line) + w <= limit + 0.5) {
      line.push(...seg);
      continue;
    }
    for (const c of seg) {
      if (line.length > 0 && c.ch !== " " && sum(line) + c.w > limit + 0.5) close();
      line.push(c);
    }
  }
  if (line.length > 0 || lines.length === 0 || list.at(-1)?.brk === true) close();
  return { lines, approximate };
}
