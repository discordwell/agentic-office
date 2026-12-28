// The read-back's compare of the marks of the words the agent kept from the base (readback.ts), apart for its size:
// each word with the marks of its characters, and the words of both sides paired by a longest common run; and of a
// line's links, each its words and where it leads.
import type { InlineToken, Mark } from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { sameText } from "../docx/diff/index.ts";

interface Word {
  readonly text: string;
  readonly marks: string;
}

/**
 * A text's words, each with the marks of its characters. A link's underline is its style's, which a save gives and
 * takes with the link whatever its line writes (docx/diff/links.ts asLinked), so none of its words says it.
 */
function wordsOf(tokens: readonly InlineToken[], linked = false): Word[] {
  const out: Word[] = [];
  let text = "";
  let marks = "";
  const flush = (): void => {
    if (text !== "") out.push({ text: foldMap(text).folded, marks });
    [text, marks] = ["", ""];
  };
  for (const t of tokens) {
    if (t.t === "link") {
      flush();
      out.push(...wordsOf(t.children, true));
      continue;
    }
    if (t.t !== "text") {
      flush();
      continue;
    }
    for (const ch of t.text) {
      if (/\s/u.test(ch)) {
        flush();
        continue;
      }
      text += ch;
      marks = t.marks
        .filter((m) => !linked || m !== "u")
        .sort()
        .join(",");
    }
  }
  flush();
  return out;
}

/**
 * A text's links in order, each its target and its words; two beside each other to one place are one. A note's mark
 * among the words is left out: its number is the rendering's, and the text compares which note it names.
 */
function linksOf(
  tokens: readonly InlineToken[],
): { readonly target: string; readonly words: string }[] {
  const out: { target: string; words: string }[] = [];
  let last = "";
  for (const t of tokens) {
    if (t.t === "text" && t.text === "") continue;
    const before = last === "" ? undefined : out.at(-1);
    last = t.t === "link" ? t.target : "";
    if (t.t !== "link") continue;
    const words = foldMap(tokensMatchText(t.children.filter((c) => !(c.t === "atom" && c.atom === "note_ref")))).folded;
    if (before?.target === t.target) before.words += words;
    else out.push({ target: t.target, words });
  }
  return out.filter((l) => l.words !== "");
}

/** The first link that does not read as the agent wrote it, or null. */
export function linkDiffers(
  wrote: readonly InlineToken[],
  now: readonly InlineToken[],
): string | null {
  const [a, r] = [linksOf(wrote), linksOf(now)];
  for (let i = 0; i < Math.max(a.length, r.length); i++) {
    const [x, y] = [a[i], r[i]];
    if (x?.target !== y?.target || x?.words !== y?.words)
      return `the link on "${(x ?? y)?.words ?? ""}"`;
  }
  return null;
}

/** The lengths of the longest common runs of a[i..] and b[j..], by word text. */
function lcsTable(a: readonly Word[], b: readonly Word[]): (i: number, j: number) => number {
  const t: number[][] = Array.from({ length: a.length + 1 }, () =>
    Array.from({ length: b.length + 1 }, () => 0),
  );
  const at = (i: number, j: number): number => t[i]?.[j] ?? 0;
  for (let i = a.length - 1; i >= 0; i--)
    for (let j = b.length - 1; j >= 0; j--) {
      const same = a[i]?.text === b[j]?.text;
      (t[i] as number[])[j] = same ? at(i + 1, j + 1) + 1 : Math.max(at(i + 1, j), at(i, j + 1));
    }
  return at;
}

/** The pairs of an LCS of two word lists by text, as index pairs. */
function lcs(a: readonly Word[], b: readonly Word[]): [number, number][] {
  const at = lcsTable(a, b);
  const pairs: [number, number][] = [];
  for (let i = 0, j = 0; i < a.length && j < b.length;) {
    if (a[i]?.text === b[j]?.text) pairs.push([i++, j++]);
    else if (at(i + 1, j) >= at(i, j + 1)) i++;
    else j++;
  }
  return pairs;
}

/** The marks a line's style gives before the save, where the line keeps its style, and once it is saved. */
export interface StyleMarks {
  readonly before: readonly Mark[] | null;
  readonly now: readonly Mark[];
}

/**
 * What a line's [ ] says, without its "other formatting" where the save turns a mark of the line's own style: a word
 * set by hand against the style may agree with it then, and one that agreed may stand against it.
 */
export const asTurned = (meta: readonly string[], { before, now }: StyleMarks): string[] =>
  before === null || before.join() === now.join() ? [...meta] : meta.filter((m) => m !== "other formatting");

/**
 * The marks of each word the agent kept from the base, against the rendering: the first that differs, or null. A mark
 * the line's style gives is not printed, so it is left out on both sides: a style the save first gives a look may give
 * a mark the words kept by hand, and one that gives a mark no more leaves it to the words that have it by hand.
 */
export function keptMarks(
  was: readonly InlineToken[] | null,
  wrote: readonly InlineToken[],
  now: readonly InlineToken[],
  style: StyleMarks,
): string | null {
  if (was === null || sameText(wrote, now)) return null;
  const [w, a, r] = [wordsOf(was), wordsOf(wrote), wordsOf(now)];
  const kept = new Set(lcs(w, a).flatMap(([i, j]) => (w[i]?.marks === a[j]?.marks ? [j] : [])));
  const given = [...style.now, ...(style.before ?? [])];
  const own = (x: Word | undefined): string =>
    (x?.marks ?? "")
      .split(",")
      .filter((m) => !given.includes(m as Mark))
      .join(",");
  for (const [j, k] of lcs(a, r))
    if (kept.has(j) && own(a[j]) !== own(r[k])) return `the marks of "${a[j]?.text ?? ""}"`;
  return null;
}
