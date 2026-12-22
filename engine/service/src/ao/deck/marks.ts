// How the lines of a box are marked where a bullet goes: with one, with the number of a numbered list, or with neither.
// A number the deck draws stands before its line's words as the folder shows it. One typed there is the line's number in
// a run of them, `1.` `2.` `3.` (also `1)`, `a.`, `a)`), and in a list the deck numbers; alone, on a line whose deck
// draws neither bullet nor number, or after a typed bullet, it is words. On an agenda and a closing slide, whose lines
// are counted, a run of `• 1.` is numbers too.
import { wordsIn } from "./parse-line.ts";
import type { Known, ListNumber, ParaNode } from "./tree.ts";

/** A bullet glyph typed before a new line's words. */
const GLYPH = /^[•◦▪▫‣⁃–—*●○■□➢✓-]\s+/u;

/** A glyph typed in place of the one the deck draws before a line's words; a dash as long as `—` starts words. */
const IN_PLACE = /^[•◦▪▫‣⁃–*●○■□➢✓-]\s+(?=\S)/u;

/** A number the deck draws before a paragraph: `3.`, `b)`, `iv.`. */
const NUMBER = /^(?:\d{1,3}|[a-z]{1,4})[.)]$/iu;

/** A number typed before a line's words, and the words. */
const TYPED = /^((?:[1-9]\d{0,2}|[a-z])[.)])\s+(?=\S)/u;

/** A line's number, or its place in a list with none typed (`mark` null), and its words without it. */
interface Numbered {
  readonly mark: string | null;
  readonly words: string;
  /** Whether the deck draws the line's number, which it does whatever the lines beside it say. */
  readonly drawn: boolean;
}

/** A box's line as read by itself. */
export interface DraftPara extends Omit<ParaNode, "number" | "bulleted"> {
  readonly numbered: Numbered | null;
  /** Written with a bullet. */
  readonly bulleted: boolean;
}

/**
 * The bullet a paragraph's words start with: the one the base drew for its anchor, or a common glyph on a new line. A
 * paragraph the base drew no bullet for keeps its words whole: "9. " typed in the file is its words.
 */
function withoutBullet(s: string, drawn: string | undefined, anchor: string | null): string {
  if (drawn !== undefined && s.startsWith(`${drawn} `)) return s.slice(drawn.length + 1);
  return anchor !== null ? s : s.replace(GLYPH, "");
}

/**
 * How a line's start marks its bullet: with one (the one the deck draws for it, the folder's `•`, or a glyph on a new
 * line); with none, on a line whose deck draws a bullet (not a number) or a new line; or neither, on a line the deck
 * draws nothing or a number for, written without it.
 */
function markOf(s: string, drawn: string | undefined, anchor: string | null): "bullet" | "none" | "kept" {
  if (anchor === null) return GLYPH.test(s) ? "bullet" : "none";
  if ((drawn !== undefined && s.startsWith(`${drawn} `)) || s.startsWith("• ")) return "bullet";
  return drawn === undefined || NUMBER.test(drawn) ? "kept" : "none";
}

/**
 * The number a line may have, by itself: null on one whose deck draws nothing before it, and on one with a bullet, but
 * on a slide whose lines are `counted`.
 */
function numberOf(s: string, drawn: string | undefined, anchor: string | null, counted: boolean): Numbered | null {
  const [head = "", mark = null] = TYPED.exec(s) ?? [];
  const words = wordsIn(s.slice(head.length));
  if (drawn !== undefined && NUMBER.test(drawn)) {
    if (s.startsWith("• ")) return null;
    return s.startsWith(`${drawn} `)
      ? { mark: drawn, words: wordsIn(s.slice(drawn.length + 1)), drawn: true }
      : { mark: mark ?? drawn, words, drawn: true };
  }
  if (anchor !== null) return drawn === undefined || mark === null ? null : { mark, words, drawn: false };
  if (!GLYPH.test(s)) return { mark, words, drawn: false };
  const after = s.replace(GLYPH, "");
  const both = counted ? TYPED.exec(after) : null;
  return both === null ? null : { mark: both[1] ?? null, words: wordsIn(after.slice(both[0].length)), drawn: false };
}

/** What stands after a line's anchor, another glyph typed in place of the bullet or the number the deck draws read as `•`. */
const bulletKept = (s: string, drawn: string | undefined): string =>
  drawn === undefined || s.startsWith(`${drawn} `) ? s : s.replace(IN_PLACE, "• ");

/** A line of a box, by itself: `typed` what stands after its anchor. */
export function draftPara(
  typed: string,
  at: { readonly anchor: string | null; readonly level: number; readonly line: number },
  known: Known,
): DraftPara {
  const drawn = at.anchor === null ? undefined : known.bullets.get(at.anchor);
  const s = bulletKept(typed, drawn);
  const mark = markOf(s, drawn, at.anchor);
  return {
    ...at,
    text: wordsIn(withoutBullet(s, drawn, at.anchor)),
    unbulleted: mark === "none",
    bulleted: mark === "bullet",
    numbered: numberOf(s, drawn, at.anchor, known.counted === true),
  };
}

interface List {
  /** How its numbers are written: figures or letters, and the sign after them. */
  readonly form: string;
  readonly lines: number[];
  /** Whether the deck numbers one of its lines. */
  drawn: boolean;
  last: number;
}

const formOf = (mark: string): string => `${/^\d/u.test(mark) ? "1" : "a"}${mark.at(-1) ?? ""}`;
const countOf = (mark: string): number => (/^\d/u.test(mark) ? Number.parseInt(mark, 10) : mark.charCodeAt(0) - 96);

/** Whether a line goes on a list: any number of its form in one the deck numbers, else the next, or a 1 after 1s. */
function goesOn(list: List, n: Numbered): boolean {
  if (n.mark === null) return list.drawn;
  if (formOf(n.mark) !== list.form) return false;
  const k = countOf(n.mark);
  return list.drawn || n.drawn || k === list.last + 1 || (k === 1 && list.last === 1);
}

/**
 * The numbered lists of a box, each the places of its lines: a line of another mark at its level ends one, deeper lines
 * do not, as a list is counted. A list is one the deck numbers, or two lines or more.
 */
function listsOf(paras: readonly DraftPara[]): number[][] {
  const open = new Map<number, List>();
  const all: List[] = [];
  paras.forEach((p, k) => {
    if (p.text === "") return;
    for (const level of open.keys()) if (level > p.level) open.delete(level);
    const n = p.numbered;
    const list = open.get(p.level);
    if (n !== null && list !== undefined && goesOn(list, n)) {
      list.lines.push(k);
      list.drawn ||= n.drawn;
      list.last = n.mark === null ? list.last : countOf(n.mark);
      return;
    }
    open.delete(p.level);
    if (n?.mark == null) return;
    const fresh = { form: formOf(n.mark), lines: [k], drawn: n.drawn, last: countOf(n.mark) };
    open.set(p.level, fresh);
    all.push(fresh);
  });
  return all.filter((l) => l.drawn || l.lines.length > 1).map((l) => l.lines);
}

const alone = ({ numbered: _n, bulleted, ...p }: DraftPara): ParaNode => ({
  ...p,
  number: null,
  ...(bulleted && p.anchor === null ? { bulleted } : {}),
});

/**
 * A box's lines with their marks read together. A new line with no bullet draws none only in a box with a line written
 * with a bullet or a number, since a list written with no bullet at all is the deck's own list. In a box the deck
 * numbers a line in, the number typed before a new line is never its words.
 */
export function boxLines(paras: readonly DraftPara[]): ParaNode[] {
  const lists = new Map<number, ListNumber>();
  for (const lines of listsOf(paras)) {
    const led = paras[lines[0] ?? 0];
    for (const k of lines)
      lists.set(k, { mark: paras[k]?.numbered?.mark ?? null, first: led?.numbered?.mark ?? "", led: led?.anchor ?? null });
  }
  const marked = lists.size > 0 || paras.some((p) => p.bulleted);
  const draws = paras.some((p) => p.numbered?.drawn === true);
  return paras.map((p, k) => {
    const number = lists.get(k);
    const one = alone(p);
    if (number !== undefined)
      return { ...alone({ ...p, bulleted: false }), number, unbulleted: false, text: p.anchor === null && !draws ? p.text : (p.numbered?.words ?? p.text) };
    if (p.anchor !== null) return one;
    if (draws) return { ...one, unbulleted: false, text: p.text.replace(/^\d{1,2}[.)]\s+/u, "") };
    return marked ? one : { ...one, unbulleted: false };
  });
}

/** The notes' lines, which draw no bullet the folder writes: a number typed there is words. */
export const noteLines = (paras: readonly DraftPara[]): ParaNode[] => paras.map(alone);

/** A line's words without the number of its list typed before them. */
export const unnumbered = (p: ParaNode): string =>
  p.number?.mark != null && p.text.startsWith(`${p.number.mark} `)
    ? p.text.slice(p.number.mark.length).trimStart()
    : p.text;
