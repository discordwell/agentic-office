// The look flags: what a reader of the slides sees as unfinished, told to the model so it can fix it unasked. A title
// whose last line is one word or whose lines part a figure from its word ("by 2 / August"), with the width that keeps
// them together by the core's own fit and, for a word alone, where a ↵ sets it on two lines that each fit; a title
// whose ↵ leaves a part that wraps; a slide whose content ends in its top half; a placeholder that sits off where
// the same placeholder sits on the other slides of its layout (a picture centred in that place sits on it); words set
// under 12 pt with room to grow; a lone picture off its area's middle (aside.ts), a wide column of short text
// (columns.ts), a box its words leave half empty (sparse.ts) and a chart's value axis that draws bare numbers
// (chart.ts), and composed pieces packed so tight their words are small (dense.ts). Flags only, never a refusal, and a
// read carries at most LOOK_CAP.
import type { DeckFlag, FontMetricsSource } from "@agentic-office/contracts";
import { wholeEmu, type Box, type Emu } from "@agentic-office/types";
import { layoutBody, type BodyFit } from "../fit/index.ts";
import {
  masterOf,
  type DeckModel,
  type PieceModel,
  type RunModel,
  type SlideModel,
  type TextBody,
} from "../pml/index.ts";
import { plainText } from "./text.ts";
import { underTable } from "./under-table.ts";

/** At most this many look flags in one read, the first slides' first. */
export const LOOK_CAP = 6;
export type LookFlag = Extract<
  DeckFlag,
  {
    flag:
      | "title_break"
      | "title_wraps"
      | "half_empty"
      | "off_layout"
      | "small_type"
      | "picture_aside"
      | "wide_column"
      | "sparse_box"
      | "same_notes"
      | "bare_axis"
      | "axis_above_zero"
      | "dense_pieces";
  }
>;
const LOOKS: ReadonlySet<string> = new Set([
  "title_break",
  "title_wraps",
  "half_empty",
  "off_layout",
  "small_type",
  "picture_aside",
  "wide_column",
  "sparse_box",
  "same_notes",
  "bare_axis",
  "axis_above_zero",
  "dense_pieces",
]);
export const isLook = (f: DeckFlag): f is LookFlag => LOOKS.has(f.flag);

const IN = 914_400;
const TITLES: ReadonlySet<string> = new Set(["title", "ctrTitle"]);
const FOOTERS: ReadonlySet<string> = new Set(["dt", "ftr", "sldNum", "hdr"]);
/** A measured fit's band: kerning is not applied. */
const BAND = 0.02;
const FIGURE = /^[$£€]?\d[\d,.]*(%|[kmb]n?)?$/iu;
const WORD = /^\p{L}/u;

/** The title's words by line, as the fit laid them out; null when the lines do not cover the text exactly. */
function linesOf(text: string, counts: readonly number[]): string[] | null {
  const chars = Array.from(text);
  if (counts.reduce((a, b) => a + b, 0) !== chars.length) return null;
  let at = 0;
  return counts.map((n) => {
    const line = chars
      .slice(at, at + n)
      .join("")
      .trim();
    at += n;
    return line;
  });
}

/** The words a reader sees broken: a figure parted from its word, else a last line of one word. */
export function brokenWords(lines: readonly string[]): { words: string; alone: boolean } | null {
  if (lines.length < 2) return null;
  for (let k = 0; k + 1 < lines.length; k++) {
    const last = lines[k]?.split(/\s+/u).at(-1) ?? "";
    const first = lines[k + 1]?.split(/\s+/u)[0] ?? "";
    if (FIGURE.test(last) && WORD.test(first)) return { words: `${last} ${first}`, alone: false };
  }
  const end = lines.at(-1)?.split(/\s+/u) ?? [];
  const words = lines.join(" ").split(/\s+/u).length;
  return end.length === 1 && words >= 4 ? { words: end[0] ?? "", alone: true } : null;
}

type Broken = { words: string; alone: boolean } | null;

/** Where a title's text is laid: its slide, its piece's path, and the fonts that measure it. */
interface TitleAt {
  readonly deck: DeckModel;
  readonly slide: SlideModel;
  readonly path: readonly number[];
  readonly fonts: FontMetricsSource;
}

/**
 * The break a reader sees in a one-paragraph title laid in `b`, 2% narrower or 2% wider, a measured fit's band, so a
 * break another program draws is caught. A ↵ (a forced line break) holds no character of a line.
 */
function brokenIn(c: TitleAt, t: TextBody, b: Box): Broken {
  const first = t.paragraphs[0];
  const text = first === undefined ? "" : plainText(first).replaceAll("↵", "");
  const at = (k: number): Broken => {
    const box = { ...b, w: wholeEmu(b.w * k) };
    const laid = layoutBody(t, box, c.deck, c.slide, { piece: c.path }, c.fonts);
    const lines = linesOf(text, laid.counts[0] ?? []);
    return lines === null ? null : brokenWords(lines);
  };
  return at(1 - BAND) ?? at(1 + BAND);
}

/** The box `b` at the narrow edge of a measured fit's band, where another program's words take more room. */
const narrow = (b: Box): Box => ({ ...b, w: wholeEmu(b.w * (1 - BAND)) });

/**
 * The title's words written with a ↵ for the one space that sets them on two lines, each within its box at the band's
 * narrow edge and leaving no word broken, with the most even lines; null when no space does, or the title holds more
 * than plain words.
 */
function balanced(c: TitleAt, t: TextBody, b: Box): string | null {
  const first = t.paragraphs[0];
  const run = first?.runs[0];
  if (first === undefined || run?.kind !== "text" || first.runs.length !== 1) return null;
  const words = run.text.split(" ");
  let best: { text: string; spread: number } | null = null;
  for (let i = 1; i < words.length; i++) {
    const [a, z] = [words.slice(0, i).join(" "), words.slice(i).join(" ")];
    const runs: RunModel[] = [
      { ...run, text: a },
      { kind: "break", props: run.props, src: run.src },
      { ...run, text: z },
    ];
    const body = { ...t, paragraphs: [{ ...first, runs }] };
    if (brokenIn(c, body, b) !== null) continue;
    const laid = layoutBody(body, narrow(b), c.deck, c.slide, { piece: c.path }, c.fonts);
    const counts = laid.counts[0] ?? [];
    if (counts.length !== 2 || laid.needs > laid.has) continue;
    const spread = Math.max(...counts) - Math.min(...counts);
    if (best === null || spread < best.spread) best = { text: `${a}↵${z}`, spread };
  }
  return best?.text ?? null;
}

/**
 * A title written with a ↵ whose part between breaks wraps in `b` at the band's narrow edge: the first such part and
 * the lines the title takes; null when each part keeps to a line.
 */
function wrapsIn(c: TitleAt, t: TextBody, b: Box): { words: string; lines: number } | null {
  const first = t.paragraphs[0];
  const parts = first === undefined ? [] : plainText(first).split("↵");
  if (parts.length < 2) return null;
  const counts = layoutBody(t, narrow(b), c.deck, c.slide, { piece: c.path }, c.fonts).counts[0] ?? [];
  if (counts.length <= parts.length) return null;
  // A part's lines are those whose characters add up to its own: no line runs across a break.
  let k = 0;
  for (const part of parts) {
    const own = Array.from(part).length;
    const start = k;
    if (own === 0 && counts[k] === 0) k++;
    let laid = 0;
    while (laid < own && k < counts.length) laid += counts[k++] ?? 0;
    if (laid !== own) return null;
    if (k - start > 1) return { words: part.trim(), lines: counts.length };
  }
  return null;
}

/** The title's words with each ↵ a space, as one run in the first run's look; null when it holds more than words. */
function unbroken(t: TextBody): TextBody | null {
  const first = t.paragraphs[0];
  const run = first?.runs.find((r) => r.kind === "text");
  if (first === undefined || run?.kind !== "text") return null;
  if (first.runs.some((r) => r.kind !== "text" && r.kind !== "break")) return null;
  const text = plainText(first).split("↵").map((x) => x.trim()).join(" ");
  return { ...t, paragraphs: [{ ...first, runs: [{ ...run, text }] }] };
}

/** The extra width, in 0.1 in steps up to 2 in, at which `gone` holds; null when 2 in does not. */
function widerUntil(b: Box, gone: (wider: Box) => boolean): Emu | null {
  for (let tenth = 1; tenth <= 20; tenth++) {
    const extra = Math.round((tenth * IN) / 10);
    if (gone({ ...b, w: wholeEmu(b.w + extra) })) return wholeEmu(extra);
  }
  return null;
}

/**
 * A title piece's break, with the extra width, in 0.1 in steps up to 2 in, at which the core's fit loses it, and for a
 * word alone, where a ↵ sets it on two lines; or, for a title written with a ↵, a part of it that wraps.
 */
export function titleBreak(
  deck: DeckModel,
  slide: SlideModel,
  p: PieceModel,
  path: readonly number[],
  body: BodyFit | undefined,
  fonts: FontMetricsSource,
): LookFlag | null {
  const t = p.text;
  const first = t?.paragraphs[0];
  if (!TITLES.has(p.placeholder?.type ?? "") || t == null || first === undefined) return null;
  if (t.paragraphs.length !== 1 || body === undefined) return null;
  const c: TitleAt = { deck, slide, path, fonts };
  const wraps = wrapsIn(c, t, body.box);
  if (wraps !== null) {
    const plain = unbroken(t);
    return {
      flag: "title_wraps",
      ...wraps,
      wider: widerUntil(body.box, (b) => wrapsIn(c, t, b) === null),
      balanced: plain === null ? null : balanced(c, plain, body.box),
    };
  }
  const now = brokenIn(c, t, body.box);
  if (now === null) return null;
  return {
    flag: "title_break",
    ...now,
    balanced: now.alone ? balanced(c, t, body.box) : null,
    wider: widerUntil(body.box, (b) => brokenIn(c, t, b) === null),
  };
}

const filled = (p: PieceModel): boolean =>
  p.text?.paragraphs.some((x) => plainText(x).trim() !== "") ?? false;
/** A piece a reader takes for the slide's content: not its title, a footer, hidden, or an empty placeholder. */
export function isContent(p: PieceModel): boolean {
  const ph = p.placeholder?.type ?? "";
  if (TITLES.has(ph) || FOOTERS.has(ph) || p.hidden) return false;
  return p.placeholder === null || p.kind !== "text" || filled(p);
}

/** The lowest edge a reader sees of a piece: its text's last line for a text body, else its box. */
function bottomOf(p: PieceModel, body: BodyFit | undefined): number {
  const c = body?.layout.covered;
  if (p.text !== null && body !== undefined && c != null) return body.box.y + c.y + c.h;
  return p.box.y + p.box.h;
}

/**
 * A content slide whose content ends above the middle: the flag on the piece that ends lowest. A cover or a section
 * slide, and a slide with no content but its title, is left alone.
 */
export function halfEmpty(
  deck: DeckModel,
  slide: SlideModel,
  bodies: ReadonlyMap<string, BodyFit>,
): { readonly index: number; readonly flag: LookFlag } | null {
  const layout = deck.masters.flatMap((m) => m.layouts).find((l) => l.part === slide.layout);
  if (layout?.type === "title" || layout?.type === "secHead") return null;
  if (slide.pieces.some((p) => p.placeholder?.type === "ctrTitle")) return null;
  let end: { index: number; bottom: number } | null = null;
  for (const [i, p] of slide.pieces.entries()) {
    if (!isContent(p)) continue;
    const bottom = bottomOf(p, bodies.get(String(i)));
    if (end === null || bottom > end.bottom) end = { index: i, bottom };
  }
  const h = deck.size.cy;
  if (end === null || end.bottom >= h * 0.45) return null;
  const empty = Math.round(((1 - end.bottom / h) * 100) / 5) * 5;
  return {
    index: end.index,
    flag: { flag: "half_empty", ends: wholeEmu(end.bottom), empty },
  };
}

/** 0.1 in: a placeholder this close to its siblings' place sits on it. */
const NEAR = 91_440;
const near = (a: Box, b: Box): boolean => Math.abs(a.x - b.x) < NEAR && Math.abs(a.y - b.y) < NEAR;
/** A picture inside the place, centred across it: a 4:3 photo in a wide content area sits there. */
const centredIn = (a: Box, at: Box): boolean =>
  a.x >= at.x - NEAR &&
  a.y >= at.y - NEAR &&
  a.x + a.w <= at.x + at.w + NEAR &&
  a.y + a.h <= at.y + at.h + NEAR &&
  Math.abs(a.x + a.w / 2 - (at.x + at.w / 2)) < NEAR;

/**
 * Each filled placeholder that sits off the place most of its siblings share: the same placeholder on the other slides
 * of its layout, when two or more of them agree and they are more than half. Keyed by slide index and piece index.
 */
export function offLayout(deck: DeckModel): ReadonlyMap<string, LookFlag> {
  const groups = new Map<string, { slide: number; piece: number; box: Box; pic: boolean }[]>();
  deck.slides.forEach((s, si) =>
    s.pieces.forEach((p, pi) => {
      const ph = p.placeholder;
      if (ph === null || FOOTERS.has(ph.type) || p.boxFrom === "none") return;
      if ((p.kind === "text" && !filled(p)) || underTable(deck, s, p)) return;
      const k = `${s.layout}|${ph.type}|${ph.idx}`;
      const m = { slide: si, piece: pi, box: p.box, pic: p.kind === "picture" };
      groups.set(k, [...(groups.get(k) ?? []), m]);
    }),
  );
  const out = new Map<string, LookFlag>();
  for (const members of groups.values()) {
    if (members.length < 3) continue;
    const shared = members
      .map((m) => members.filter((o) => near(o.box, m.box)))
      .sort((a, b) => b.length - a.length)[0];
    const at = shared?.[0]?.box;
    if (
      shared === undefined ||
      at === undefined ||
      shared.length < 2 ||
      shared.length * 2 <= members.length
    )
      continue;
    for (const m of members) {
      if (near(m.box, at) || (m.pic && centredIn(m.box, at))) continue;
      out.set(`${m.slide}.${m.piece}`, {
        flag: "off_layout",
        dx: wholeEmu(m.box.x - at.x),
        dy: wholeEmu(m.box.y - at.y),
        slides: shared.map((o) => o.slide + 1).slice(0, 4),
        at: { x: at.x, y: at.y },
      });
    }
  }
  return out;
}

/** Type a reader finds small on a slide: under 12 pt. */
const SMALL = 1200;
/** Room that larger type would use: an inch of the content area left below, or half a box's own height. */
const ROOM = IN;

/** A text piece's words and its largest size set on its runs, in hundredths; null when a run takes its size from above. */
function setSize(p: PieceModel): { words: number; size: number } | null {
  const runs = p.text?.paragraphs.flatMap((x) => x.runs) ?? [];
  const text = runs.flatMap((r) => (r.kind === "text" ? [r.text] : [])).join(" ");
  const words = text.split(/\s+/u).filter((w) => w !== "").length;
  let size = 0;
  for (const r of runs) {
    if (r.kind !== "text" || r.text.trim() === "") continue;
    if (r.props.size === undefined) return null;
    size = Math.max(size, r.props.size);
  }
  return size === 0 ? null : { words, size };
}

/**
 * Words set under 12 pt, four or more, in a piece the slide's author placed (not a placeholder), while there is room
 * to grow: an inch of the content area left under the slide's content, or a box whose lines cover half its height or
 * less. The flag goes on the top-level piece that holds them, the first such on the slide.
 */
export function smallType(
  deck: DeckModel,
  slide: SlideModel,
  bodies: ReadonlyMap<string, BodyFit>,
): { readonly index: number; readonly flag: LookFlag } | null {
  const area = masterOf(deck, slide)?.placeholders.find((p) => p.type === "body")?.box;
  let ends = 0;
  for (const [i, p] of slide.pieces.entries())
    if (isContent(p)) ends = Math.max(ends, bottomOf(p, bodies.get(String(i))));
  const below = area == null ? 0 : area.y + area.h - ends;
  const visit = (p: PieceModel, path: readonly number[]): number | null => {
    if (p.placeholder !== null) return null;
    for (const [i, c] of p.children.entries()) {
      const r = visit(c, [...path, i]);
      if (r !== null) return r;
    }
    const set = setSize(p);
    if (set === null || set.words < 4 || set.size >= SMALL) return null;
    const body = bodies.get(path.join("."));
    const c = body?.layout.covered;
    const roomy = body !== undefined && c != null && c.h * 2 <= body.box.h;
    return below >= ROOM || roomy ? set.size : null;
  };
  for (const [i, p] of slide.pieces.entries()) {
    const size = visit(p, [i]);
    if (size !== null)
      return {
        index: i,
        flag: { flag: "small_type", pt: size / 100, below: wholeEmu(Math.max(0, below)) },
      };
  }
  return null;
}
