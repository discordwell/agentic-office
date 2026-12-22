// Bold, italic, an underline, a line through, and raised and lowered figures added to or taken from words a line keeps,
// the `**`, `*`, `<u>`, `~~`, `<sup>` and `<sub>` it gains or loses on them, as doc.format calls on the base's words. They go before the line's word edit, which then finds its kept words marked
// as it gives them.
import type { InlineToken, Mark } from "@agentic-office/contracts";
import { escapeAll, parseInline, tokensMatchText } from "@agentic-office/contracts/marks";
import { wordDiff } from "@agentic-office/service/core/ops";
import { change, q, type At, type Change } from "./change.ts";

interface Units {
  readonly text: string;
  /** The marks each unit of the text shows: null for a tab, a line break or an atom. */
  readonly marks: readonly (readonly Mark[] | null)[];
  /** Where each link leads, with the units it is on. */
  readonly links: readonly string[];
}

function unitsOf(line: string): Units {
  const links: string[] = [];
  let at = 0;
  const walk = (tokens: readonly InlineToken[]): (readonly Mark[] | null)[] =>
    tokens.flatMap((t) => {
      const from = at;
      if (t.t === "link") {
        const inner = walk(t.children);
        links.push(`${from} ${at} ${t.target}`);
        return inner;
      }
      at += t.t === "text" ? t.text.length : t.t === "atom" ? t.token.length : 1;
      if (t.t === "text") return Array.from({ length: t.text.length }, () => t.marks);
      return Array.from({ length: t.t === "atom" ? t.token.length : 1 }, () => null);
    });
  const tokens = parseInline(line).tokens;
  const marks = walk(tokens);
  return { text: tokensMatchText(tokens), marks, links };
}

interface Run {
  readonly from: number;
  to: number;
  readonly on: boolean;
}

/** Where each unit of the text `a` stands in `z`, for the words an edit from one to the other keeps (core/ops). */
function keptIn(a: string, z: string): ReadonlyMap<number, number> {
  const { kept } = wordDiff(a, 0, z, true);
  return new Map(kept.flatMap((k) => [...k.docText.split("").keys()].map((c) => [k.doc + c, k.given + c] as const)));
}

/** The runs of the base's kept units whose `mark` the line turns on or off, each with what it turns it to. */
function runsOf(before: Units, after: Units, kept: ReadonlyMap<number, number>, mark: Mark): Run[] {
  const out: Run[] = [];
  for (const [k, j] of kept) {
    const was = before.marks[k];
    const now = after.marks[j];
    if (was == null || now == null || was.includes(mark) === now.includes(mark)) continue;
    const last = out.at(-1);
    if (last?.to === k && last.on === now.includes(mark)) last.to = k + 1;
    else out.push({ from: k, to: k + 1, on: now.includes(mark) });
  }
  return out;
}

/** Where each occurrence of `words` starts in `text`, overlapping ones too, as a write's `expect` counts them. */
function startsOf(text: string, words: string): number[] {
  const out: number[] = [];
  for (let at = text.indexOf(words); at !== -1; at = text.indexOf(words, at + 1)) out.push(at);
  return out;
}

/** What each mark is called, and what a format op sets where a line turns it on or off. */
const SETS: Readonly<Record<Mark, { readonly name: string; readonly op: (on: boolean) => Readonly<Record<string, unknown>> }>> = {
  b: { name: "bold", op: (bold) => ({ bold }) },
  i: { name: "italic", op: (italic) => ({ italic }) },
  u: { name: "underline", op: (underline) => ({ underline }) },
  s: { name: "line through", op: (strike) => ({ strike }) },
  sup: { name: "superscript", op: (on) => ({ script: on ? "superscript" : "baseline" }) },
  sub: { name: "subscript", op: (on) => ({ script: on ? "subscript" : "baseline" }) },
};
const MARKS = ["b", "i", "u", "s", "sup", "sub"] as const satisfies readonly Mark[];
/** Raised or lowered, as the figure of `m²` and `CO₂` is, a part of a word is meant so. */
const isScript = (m: Mark): boolean => m === "sup" || m === "sub";

const LETTER = /[\p{L}\p{N}]/u;

/** Whether a run starts or ends inside a word, which is a mark slipped by a letter more often than one meant. */
const cuts = (text: string, r: Run): boolean =>
  [r.from, r.to].some((k) => LETTER.test(text[k - 1] ?? "") && LETTER.test(text[k] ?? ""));

/**
 * The doc.format calls that turn the marks of the kept words of `anchor`, a paragraph, a one-paragraph
 * piece or a cell, from those its line `before` shows to those of `after`: none when no kept word's mark changes,
 * or when a change starts or ends inside a word, which the line's word edit then refuses.
 */
function emphasisChanges(
  at: At,
  anchor: string,
  slide: string,
  [before, after]: readonly [string, string],
): Change[] {
  const [b, n] = [unitsOf(before), unitsOf(after)];
  const kept = keptIn(b.text, n.text);
  const runs = MARKS.flatMap((m) => runsOf(b, n, kept, m).map((r) => ({ ...r, m })));
  if (runs.some((r) => !isScript(r.m) && cuts(b.text, r))) return [];
  return runs.map(({ from, to, on, m }) => {
    const words = b.text.slice(from, to);
    const starts = startsOf(b.text, words);
    const op = {
      action: "run",
      anchor,
      // A run of the whole line names no words: the paragraph is all of them.
      ...(from === 0 && to === b.text.length ? {} : { expect: escapeAll(words), exact: true }),
      ...(starts.length < 2 ? {} : { occurrence: starts.indexOf(from) + 1 }),
      ...SETS[m].op(on),
      departure: true,
    };
    const what = `{${anchor}}: ${SETS[m].name} ${on ? "set on" : "taken off"} ${q(words)}`;
    return change(at, what, "doc.format", op, [anchor], slide);
  });
}

/** A line's words, its links and which of its units have marks. */
const restOf = (line: string): string => {
  const u = unitsOf(line);
  return JSON.stringify([u.text, u.links, u.marks.map((m) => m === null)]);
};

/** A line's changes: its kept words' marks first, then `edits`, unless all else of the line is as before. */
export function withEmphasis(
  at: At,
  anchor: string,
  slide: string,
  lines: readonly [string, string],
  edits: readonly Change[],
): Change[] {
  const formats = emphasisChanges(at, anchor, slide, lines);
  const same = restOf(lines[0]) === restOf(lines[1]);
  return formats.length > 0 && same ? formats : [...formats, ...edits];
}
