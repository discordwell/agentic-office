// How a title's one paragraph breaks into lines, by the core's own fit: a figure parted from its word ("by 2 / August"),
// with the width that keeps them together, and a ↵ (a forced line break) that leaves a part that wraps, both flags; and
// where a ↵ would even a title of two lines whose second is one word, which is an offer, as such a title may stay.
import type { FontMetricsSource } from "@agentic-office/contracts";
import { wholeEmu, type Box, type Emu } from "@agentic-office/types";
import { layoutBody, type BodyFit } from "../fit/index.ts";
import type { DeckModel, PieceModel, RunModel, SlideModel, TextBody } from "../pml/index.ts";
import type { LookFlag } from "./look.ts";
import { plainText } from "./text.ts";

const IN = 914_400;
const TITLES: ReadonlySet<string> = new Set(["title", "ctrTitle"]);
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

/** What a reader sees of a title's lines, by its words; null for nothing. */
type Seen = (lines: readonly string[]) => string | null;

/** The words a reader sees broken: a figure parted from its word. */
export const brokenWords: Seen = (lines) => {
  for (let k = 0; k + 1 < lines.length; k++) {
    const last = lines[k]?.split(/\s+/u).at(-1) ?? "";
    const first = lines[k + 1]?.split(/\s+/u)[0] ?? "";
    if (FIGURE.test(last) && WORD.test(first)) return `${last} ${first}`;
  }
  return null;
};

/** The one word a title of four words or more has on its second line, its last. */
const wordAlone: Seen = (lines) => {
  const end = lines.at(-1)?.split(/\s+/u) ?? [];
  const words = lines.join(" ").split(/\s+/u).length;
  return lines.length === 2 && end.length === 1 && words >= 4 ? (end[0] ?? "") : null;
};

/** Where a title's text is laid: its slide, its piece's path, and the fonts that measure it. */
export interface TitleAt {
  readonly deck: DeckModel;
  readonly slide: SlideModel;
  readonly path: readonly number[];
  readonly fonts: FontMetricsSource;
}

/** What `seen` finds in a one-paragraph title laid in `b`. A ↵ (a forced line break) holds no character of a line. */
function seenIn(c: TitleAt, t: TextBody, b: Box, seen: Seen): string | null {
  const first = t.paragraphs[0];
  const text = first === undefined ? "" : plainText(first).replaceAll("↵", "");
  const laid = layoutBody(t, b, c.deck, c.slide, { piece: c.path }, c.fonts);
  const lines = linesOf(text, laid.counts[0] ?? []);
  return lines === null ? null : seen(lines);
}

/** The same in a box 2% narrower or 2% wider, a measured fit's band, so what another program draws is caught. */
const seenNear = (c: TitleAt, t: TextBody, b: Box, seen: Seen): string | null =>
  seenIn(c, t, { ...b, w: wholeEmu(b.w * (1 - BAND)) }, seen) ??
  seenIn(c, t, { ...b, w: wholeEmu(b.w * (1 + BAND)) }, seen);

/** The box `b` at the narrow edge of a measured fit's band, where another program's words take more room. */
const narrow = (b: Box): Box => ({ ...b, w: wholeEmu(b.w * (1 - BAND)) });

const JOINS = /^(?:and|or|but|with|for|to|in|on|at|by|from|of|that|which|before|after|until|than|as)$/iu;
const LEADS = /^(?:a|an|the|our|its|their|your|my)$/iu;

/** What a break costs over its lines' unevenness, in characters: more after a word that leads on, less before a joining one. */
function sense(before: string, after: string): number {
  if (JOINS.test(before) || LEADS.test(before)) return 12;
  return JOINS.test(after) || /[,;:]$/u.test(before) ? -8 : 0;
}

/**
 * The title's words written with a ↵ for the one space that sets them on two lines, each within its box at the band's
 * narrow edge and leaving no word broken, with the most even lines that read well; null when no space does, or the
 * title holds more than plain words.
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
    if ((seenNear(c, body, b, brokenWords) ?? seenNear(c, body, b, wordAlone)) !== null) continue;
    const laid = layoutBody(body, narrow(b), c.deck, c.slide, { piece: c.path }, c.fonts);
    const counts = laid.counts[0] ?? [];
    if (counts.length !== 2 || laid.needs > laid.has) continue;
    const uneven = Math.max(...counts) - Math.min(...counts);
    const spread = uneven + sense(words[i - 1] ?? "", words[i] ?? "");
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

/** The one paragraph of a title that ⚑ and offers judge; null for any other piece. */
const titleText = (p: PieceModel): TextBody | null =>
  TITLES.has(p.placeholder?.type ?? "") && p.text?.paragraphs.length === 1 ? p.text : null;

/**
 * The words a ↵ goes before in a title of two lines whose second is one word, to give it two even ones: the first
 * after it, and the next where the title holds that word twice. Null where the title has no such line, or no ↵ helps.
 */
export function evenedAt(c: TitleAt, p: PieceModel, b: Box): string | null {
  const t = titleText(p);
  if (t === null || seenIn(c, t, b, wordAlone) === null) return null;
  const even = balanced(c, t, b);
  if (even === null) return null;
  const words = even.split(/[ ↵]/u);
  const [first = "", next = ""] = (even.split("↵")[1] ?? "").split(" ");
  return words.filter((x) => x === first).length > 1 ? `${first} ${next}`.trim() : first;
}

/**
 * A title piece's break, with the extra width, in 0.1 in steps up to 2 in, at which the core's fit loses it; or, for a
 * title written with a ↵, a part of it that wraps.
 */
export function titleBreak(
  deck: DeckModel,
  slide: SlideModel,
  p: PieceModel,
  path: readonly number[],
  body: BodyFit | undefined,
  fonts: FontMetricsSource,
): LookFlag | null {
  const t = titleText(p);
  if (t === null || body === undefined) return null;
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
  const words = seenNear(c, t, body.box, brokenWords);
  if (words === null) return null;
  const whole = (b: Box): boolean => seenNear(c, t, b, brokenWords) === null;
  return { flag: "title_break", words, wider: widerUntil(body.box, whole) };
}
