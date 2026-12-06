// Sentence ends inside one prose block. A sentence ends at a run of `.`, `!`, `?` or `…` that is followed,
// after any closing quotes and brackets and any markers on the same line, by whitespace and a next sentence
// that does not start in lower case. Code spans and markers are opaque, so their periods end nothing.
import type { ProseBlock } from "./blocks.ts";
import { inside, type RawMarker } from "./inline.ts";
import type { TextRange } from "./types.ts";

const TERMINATORS = new Set([".", "!", "?", "…"]);
const CLOSERS = new Set(['"', "'", "”", "’", ")", "]", "*", "_", "»"]);
const OPENERS = new Set(['"', "'", "“", "‘", "(", "[", "*", "_", "`", "«"]);

// A period after one of these never ends a sentence: titles, case names, and the abbreviations of legal citation.
const HARD = new Set([
  "mr",
  "mrs",
  "ms",
  "messrs",
  "dr",
  "prof",
  "hon",
  "sen",
  "rep",
  "gov",
  "gen",
  "lt",
  "col",
  "capt",
  "sgt",
  "st",
  "mt",
  "v",
  "vs",
  "e.g",
  "i.e",
  "cf",
  "viz",
  "al",
  "admin",
  "ann",
  "app",
  "cir",
  "ct",
  "cong",
  "dist",
  "div",
  "dept",
  "fed",
  "reg",
  "regs",
  "sess",
  "stat",
  "supp",
  "pub",
  "ed",
  "rev",
  "approx",
]);
// A period after one of these ends no sentence when a number follows: "No. 117", "Sec. 4", "Nov. 17".
const NUMBERING = new Set([
  "no",
  "nos",
  "sec",
  "secs",
  "art",
  "arts",
  "ch",
  "chs",
  "para",
  "paras",
  "pt",
  "pts",
  "cl",
  "fig",
  "figs",
  "vol",
  "vols",
  "p",
  "pp",
  "n",
  "nn",
  "ex",
  "tit",
  "subch",
  "subpt",
  "jan",
  "feb",
  "mar",
  "apr",
  "jun",
  "jul",
  "aug",
  "sep",
  "sept",
  "oct",
  "nov",
  "dec",
]);
// A period after one of these ends a sentence only before a word that commonly starts one.
const SOFT = new Set([
  "etc",
  "inc",
  "co",
  "corp",
  "ltd",
  "bros",
  "jr",
  "sr",
  "id",
  "ibid",
  "a.m",
  "p.m",
]);
// "Class A. The..." ends a sentence, where "J. Ortiz" does not.
const LABELS = new Set([
  "class",
  "part",
  "schedule",
  "appendix",
  "exhibit",
  "option",
  "plan",
  "section",
  "title",
  "article",
  "chapter",
  "form",
  "table",
  "figure",
  "group",
  "tier",
  "level",
  "phase",
  "type",
  "category",
  "grade",
  "zone",
  "annex",
  "attachment",
  "step",
  "item",
]);
const STARTERS = new Set([
  "the",
  "this",
  "that",
  "these",
  "those",
  "it",
  "its",
  "a",
  "an",
  "in",
  "on",
  "at",
  "under",
  "if",
  "when",
  "each",
  "every",
  "for",
  "however",
  "but",
  "and",
  "or",
  "so",
  "because",
  "as",
  "after",
  "before",
  "since",
  "we",
  "you",
  "i",
  "they",
  "he",
  "she",
  "there",
  "here",
  "not",
  "all",
  "some",
  "most",
  "many",
  "to",
  "by",
  "from",
  "with",
  "without",
  "then",
  "also",
  "both",
  "neither",
  "either",
  "only",
  "what",
  "which",
  "who",
  "why",
  "how",
  "where",
  "note",
  "see",
  "please",
  "yes",
]);

const LOWER = /\p{Ll}/u;
const UPPER = /\p{Lu}/u;
const TOKEN_CHAR = /[\p{L}\p{N}.'’]/u;
const WORD = /^\p{L}+/u;

export function blockSentences(
  text: string,
  block: ProseBlock,
  code: readonly TextRange[],
  markers: readonly RawMarker[],
): readonly TextRange[] {
  const segments = block.segments;
  const first = segments[0];
  const last = segments[segments.length - 1];
  if (first === undefined || last === undefined) return [];
  const opaque = [...code, ...markers.map((m) => ({ start: m.offset, end: m.end }))];
  const markerAt = new Map(markers.map((m) => [m.offset, m]));
  const sentences: TextRange[] = [];
  let sentenceStart = first.start;

  segments.forEach((segment, index) => {
    for (let i = segment.start; i < segment.end; i++) {
      if (inside(opaque, i) || !TERMINATORS.has(text[i] as string)) continue;
      const termStart = i;
      let runEnd = i;
      while (
        runEnd < segment.end &&
        TERMINATORS.has(text[runEnd] as string) &&
        !inside(opaque, runEnd)
      ) {
        runEnd++;
      }
      let end = runEnd;
      while (end < segment.end && CLOSERS.has(text[end] as string) && !inside(opaque, end)) end++;
      for (;;) {
        let k = end;
        while (k < segment.end && (text[k] === " " || text[k] === "\t")) k++;
        const marker = markerAt.get(k);
        if (marker === undefined) break;
        end = marker.end;
      }
      i = end - 1;
      if (end < segment.end && !/\s/.test(text[end] as string)) continue;
      const next = nextStart(text, segments, index, end);
      if (next === null) continue;
      if (endsSentence(text, termStart, text.slice(termStart, runEnd), next)) {
        sentences.push({ start: sentenceStart, end });
        sentenceStart = next;
      }
    }
  });
  if (sentenceStart < last.end) sentences.push({ start: sentenceStart, end: last.end });
  return sentences;
}

/** The first non-whitespace offset after `from` in this block, crossing line ends, or null at the block's end. */
function nextStart(
  text: string,
  segments: readonly TextRange[],
  index: number,
  from: number,
): number | null {
  for (let s = index; s < segments.length; s++) {
    const segment = segments[s] as TextRange;
    for (let i = s === index ? from : segment.start; i < segment.end; i++) {
      if (!/\s/.test(text[i] as string)) return i;
    }
  }
  return null;
}

function endsSentence(text: string, at: number, run: string, next: number): boolean {
  let first = next;
  while (first < text.length && OPENERS.has(text[first] as string)) first++;
  const c = text[first] ?? "";
  if (LOWER.test(c)) return false;
  if (run.includes("!") || run.includes("?") || run.includes("…") || run.length > 1) return true;
  if (c === "§" || c === "¶") return false;
  const token = tokenBefore(text, at);
  if (token === "" || /^[\d.]+$/.test(token)) return true;
  const lower = token.toLowerCase();
  if (HARD.has(lower)) return false;
  if (/[0-9]/.test(c) && NUMBERING.has(lower)) return false;
  const word = (WORD.exec(text.slice(first, first + 40))?.[0] ?? "").toLowerCase();
  if (/^\p{L}$/u.test(token)) {
    if (!UPPER.test(token)) return true;
    return LABELS.has(wordBefore(text, at - token.length)) || STARTERS.has(word);
  }
  if (lower.includes(".") || SOFT.has(lower)) return STARTERS.has(word);
  return true;
}

/** The word and its inner periods just before `end`: "U.S" before the last period of "U.S.". */
function tokenBefore(text: string, end: number): string {
  let start = end;
  while (start > 0 && TOKEN_CHAR.test(text[start - 1] as string)) start--;
  return text.slice(start, end).replace(/^[.'’]+/, "");
}

function wordBefore(text: string, end: number): string {
  let stop = end;
  while (stop > 0 && /\s/.test(text[stop - 1] as string)) stop--;
  let start = stop;
  while (start > 0 && /\p{L}/u.test(text[start - 1] as string)) start--;
  return text.slice(start, stop).toLowerCase();
}
