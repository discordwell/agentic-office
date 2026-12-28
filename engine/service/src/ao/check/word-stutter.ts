// What a replacement leaves in a sentence where it took up a word too many or too few: "the the harbour office", "Orchard
// Marine Marine", "let by Orchard Ltd..", "ropes, , paint". Read in the new lines alone, and only what nobody means to
// write: "had had" is good English, and a town may be called Walla Walla. So any other word that stands twice counts only
// where the old file had it once between the same words.
import type { OpenDocument } from "@agentic-office/contracts";
import { viewOf, type Named } from "../../core/index.ts";
import { textContent, TOKEN } from "../../core/xml/index.ts";
import { cut, some, type Finding } from "./things.ts";
import { countsSince, misfitsIn } from "./word-misfits.ts";
import { spaced, tokensOf } from "./word-tokens.ts";

/** Words that never stand twice in a row, and what a firm's name ends with. */
const SMALL = "the|an|of|and|or|for|with|from|million|billion|thousand";
const FIRM = "Ltd|Limited|Inc|LLC|LLP|plc|GmbH";
const MARKS: readonly RegExp[] = [
  new RegExp(`(?<![\\p{L}\\p{N}.’'-])(?:(${SMALL})[ \\u00a0]\\1|(${FIRM})\\.?[ \\u00a0]\\2)(?![\\p{L}\\p{N}’'-])`, "giu"),
  /\p{L}\.\.(?=["”’)\]]?(?:\s|$))/gu,
  // In "[XX, , depth, 4 m]" a code leaves one of its places empty.
  /\p{L},\s?,(?=\s)(?![^[\]]*\])/gu,
  // "openGate ()," "gate. Open ()" and "gate () {" are a program's own.
  /(?<=\p{L} )(?<!(?:(?:[\p{Ll}\d]\p{Lu}|_)\S*|\. \p{L}+) )\(\s*\)(?=[\s.,;]|$)(?! ?\p{L}*[{=>])/gu,
  /([£€])\s?\1(?=\d)/gu,
  /\d\s?% ?per ?cent\b/giu,
];
/** A word that stands twice in a row, with the word before it and the one behind; not the name of a mark and of what it is set to, `<value value="4"/>`. */
const TWICE = /(?:(\S+)[ \u00a0])?(?<![\p{L}\p{N}_.’'-])(\p{L}{2,})[ \u00a0]\2(?![\p{L}\p{N}_’'=-])([ \u00a0]?\S+)?/gu;
/** Words that good English says twice, what a program closes one part after another with, and what cells side by side hold, which a PDF's line has in a row. */
const MEANT: ReadonlySet<string> = new Set(["endif", "endfor", "endwhile", "enddo", "esac", "fi", "had", "that", "very", "so", "no", "is", "in", "on", "do", "her", "it", "to", "yes", "true", "false", "none"]);

interface Stutter {
  readonly text: string;
  readonly at: number;
  readonly found: string;
}
/** Two places to put a tick into, as in "Yes ( )  No ( )". */
const TICKS = /\(\s+\).*\(\s+\)/su;
const TICK = /^\(\s+\)$/u;
/** What a text says twice or misses by its own words alone. */
export const marksIn = (text: string): Stutter[] =>
  MARKS.flatMap((mark) => [...text.matchAll(mark)].map((m) => ({ text, at: m.index, found: m[0] }))).filter((s) => !TICK.test(s.found) || !TICKS.test(text));
/** The old texts in one, a blank round each, and between two a sign that no text has. */
const joined = new WeakMap<readonly string[], string>();
function inOne(was: readonly string[]): string {
  const known = joined.get(was) ?? was.map((t) => ` ${t} `).join("\0");
  joined.set(was, known);
  return known;
}
/** The words that stand twice where one of the old texts had them once, between the same words. */
export function twiceSince(text: string, was: readonly string[]): Stutter[] {
  return [...text.matchAll(TWICE)].flatMap((m): Stutter[] => {
    const [, before = "", word = "", after = ""] = m;
    // "xxxx xxxx" stands for words.
    if (MEANT.has(word.toLowerCase()) || new Set(word.toLowerCase()).size < 2 || (before === "" && after === "")) return [];
    const [once, twice] = [`${before} ${word}${after}`.trim(), `${word} ${word}`];
    return inOne(was).includes(` ${once} `) ? [{ text, at: text.indexOf(twice, m.index), found: twice }] : [];
  });
}
/** The words round what was found, as a reader looks for them. */
function round({ text, at, found }: Stutter): string {
  const end = text.indexOf(" ", at + found.length + 12);
  return cut(text.slice(text.lastIndexOf(" ", Math.max(0, at - 12)) + 1, end < 0 ? text.length : end).trim(), 64);
}

export function stutters(at: string, was: readonly string[], now: readonly string[]): Finding[] {
  const had = new Set(was);
  const news = [...new Set(now)].filter((text) => !had.has(text)).map((text) => ({ text, marks: marksIn(text) }));
  // The old texts are looked through only where a new one has something to hold against them.
  const known = new Set(news.some(({ marks }) => marks.length > 0) ? [...had].flatMap(marksIn).map((s) => s.found.toLowerCase()) : []);
  const all = news.flatMap(({ text, marks }) => [...marks.filter((s) => !known.has(s.found.toLowerCase())), ...twiceSince(text, was)]);
  const said = [...new Set(all.map((s) => `"${round(s)}"`))];
  return [
    ...(said.length === 0 ? [] : [{
      key: `stutter ${said.join("|")}`,
      at,
      seen: `the new words have a slip in them, a word or a mark twice or an empty place: ${some(said)}`,
      fix: "Take out what is too much, and write what an empty place lacks or take that out",
      rank: 1 as const,
    }]),
    ...misfits(at, was, now),
  ];
}

/** Small words and endings of the new lines that do not fit the word beside them. */
function misfits(at: string, was: readonly string[], now: readonly string[]): Finding[] {
  const had = new Set(was);
  const news = [...new Set(now)].filter((text) => !had.has(text)).map((text) => ({ text, own: misfitsIn(text) }));
  const known = new Set(news.some(({ own }) => own.length > 0) ? [...had].flatMap(misfitsIn).map((m) => m.found.toLowerCase()) : []);
  const all = news.flatMap(({ text, own }) => [...own.filter((m) => !known.has(m.found.toLowerCase())), ...countsSince(text, was, now)].map((m) => ({ ...m, text })));
  const said = [...new Set(all.map((m) => `"${round(m)}" (${m.right})`))];
  return said.length === 0 ? [] : [{ key: `misfit ${said.join("|")}`, at, seen: `the new words do not fit each other: ${some(said)}`, fix: "Make the small word or the ending fit the word beside it", rank: 1 }];
}

/** What shows something between a paragraph's words that is no word of its own: a formula, a picture, a note's number. */
const SHOWS: ReadonlySet<string> = new Set(["m:oMath", "w:drawing", "w:pict", "w:object", "w:sym", "w:footnoteReference", "w:endnoteReference", "w:ruby"]);
const STRUCK: ReadonlySet<string> = new Set(["w:del", "w:moveFrom"]);

function textAt(n: Named, p: number): string {
  let out = "";
  for (let i = p + 1; i < (n.t.pair[p] ?? p); i++) {
    if (n.t.kind[i] !== TOKEN.start && n.t.kind[i] !== TOKEN.empty) continue;
    const name = n.name[i] ?? "";
    if (name === "w:t") out += textContent(n.t, i);
    else if (name === "w:tab" || name === "w:br" || name === "w:cr") out += " | ";
    else if (name === "w:noBreakHyphen") out += "-";
    else if (SHOWS.has(name)) out += "▯";
    if (name === "w:p" || STRUCK.has(name) || SHOWS.has(name)) i = Math.max(i, n.t.pair[i] ?? i);
  }
  return spaced(out);
}
/** The paragraphs of a Word file as they read, with a sign for what is shown among the words. */
export const wordTexts = (doc: OpenDocument): string[] => viewOf(doc).wdoc.stories.flatMap(({ named: n }) => tokensOf(n, "w:p").map((p) => textAt(n, p)));
