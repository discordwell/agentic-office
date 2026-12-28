// A word that a drawn page cuts in two inside the word, "Featherston" over "haugh", as the place it stands in is too
// narrow for it: a column that fits itself, a table in another's cell, a box. Nothing in the file says so. A word that a
// fixed column has to break is named by the file alone (word-tables.ts), with widths for it.
import { listed, type Finding } from "@agentic-office/service/ao/check";
import type { Laid } from "../page-note.ts";
import type { BodyTables } from "@agentic-office/service/ao/found";
import { drawnText, newSince, type Placed } from "./since.ts";

/** Fewer letters than this are as often two words, one under the other. */
const LEAST = 6;
const NAMED = 3;
/** More drawn lines than this under each other hold no one word. */
const LINES = 6;

export interface CutWord {
  readonly word: string;
  readonly first: string;
  readonly page: number;
}

const LETTERS = /^\p{L}+$/u;
const small = (t: string): string => t.normalize("NFKC").toLowerCase();
/** The words of a drawn line, with no sign before or after them. */
const tokens = (line: string): string[] => line.split(/\s+/u).flatMap((t) => t.replace(/^[^\p{L}\p{N}]+|[^\p{L}\p{N}]+$/gu, "") || []);

/**
 * The words of the file's lines that stand whole on fewer places of the pages than the file has them, and in parts on
 * lines under each other. Where each part is a word of the file by itself, "an" over "other", it is no cut.
 */
export function cutWords({ pages, lines }: Laid): CutWord[] {
  const held = new Map<string, number>();
  for (const l of lines) for (const w of l.words.split(" ")) held.set(w, (held.get(w) ?? 0) + 1);
  const drawn = pages.flatMap((p) => p.lines.map((l) => ({ page: p.page, tokens: tokens(l) })));
  const whole = Map.groupBy(drawn.flatMap((d) => d.tokens.flatMap((t) => small(t).split(/[^\p{L}\p{N}]+/u))), (t) => t);
  const out = new Map<string, CutWord>();
  const ends = (k: number, left: string): string[] | null => {
    for (const t of drawn[k]?.tokens ?? []) {
      if (!LETTERS.test(t) || !left.startsWith(small(t))) continue;
      const rest = left.slice(small(t).length);
      const on = rest === "" ? [] : ends(k + 1, rest);
      if (on !== null) return [t, ...on];
    }
    return null;
  };
  for (const [word, times] of held) {
    if (word.length < LEAST || !LETTERS.test(word) || (whole.get(word)?.length ?? 0) >= times) continue;
    for (const [k, d] of drawn.entries()) {
      const parts = ends(k, word);
      if (parts === null || parts.length < 2 || parts.length > LINES || parts.every((t) => held.has(small(t)))) continue;
      out.set(word, { word: parts.join(""), first: parts[0] ?? "", page: d.page });
      break;
    }
  }
  return [...out.values()];
}

/** The words of the tables that the file alone shows to break some of theirs: what is said of one gives widths for all its words. */
export function wordsNamed(lines: Laid["lines"], { broken, tables }: BodyTables): Set<string> {
  const starts = lines.flatMap((l, k) => (l.table === undefined ? [] : [k]));
  const own = starts.length === tables ? broken.map((t) => starts[t.at] ?? lines.length) : [];
  const rows = own.flatMap((from) => {
    const to = lines.findIndex((l, k) => k > from && l.row === undefined);
    return lines.slice(from + 1, to < 0 ? undefined : to);
  });
  return new Set([...broken.flatMap((t) => t.words.map((w) => small(w.word))), ...rows.flatMap((l) => l.words.split(" "))]);
}

/** What is said of the words cut now; `was`: the file as it was, null where that is not known; `said`: those named by the file alone. */
export function cutWordsSaid(now: Laid, was: Laid | null, said: ReadonlySet<string>): Finding[] {
  const text = small(drawnText(now));
  const of = (c: CutWord): Placed => ({ words: small(c.word), page: c.page });
  const fresh = newSince(cutWords(now), was === null ? [] : cutWords(was), { now: of, was: of }, (w) => text.includes(w));
  const all = fresh.filter((c) => !said.has(small(c.word)));
  if (all.length === 0) return [];
  const named = all.slice(0, NAMED).map((c) => `"${c.word}" after "${c.first}" on page ${c.page}`);
  return [
    {
      key: `cut words ${all.map((c) => c.word).join("|")}`,
      at: "the text, as LibreOffice ends the lines",
      seen: `${all.length === 1 ? "a word is" : "words are"} cut in two, as the column is too narrow: ${listed([...named, ...(all.length > NAMED ? [`${all.length - NAMED} more`] : [])])}`,
      fix: "Give that column more of the table's width, in its cells and in the table's grid alike",
      rank: 2,
    },
  ];
}
