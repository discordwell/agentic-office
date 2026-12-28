// The guard over every `change`: the words that an edit brings stand, once the call is done, where the edit put them: in a
// line that is told as a change of that edit, or of none, or in the line it names. Else the call refuses the edit. Nothing
// here knows how the edits were written, so it cannot be wrong together with that. An edit that changed nothing has a note
// that says so, and is not looked at. The words are read as a join counts them.
import { readIn } from "./join/counted.ts";
import type { Refusal } from "./types.ts";

/** One line's words that an edit brings; `of`: what the line that has them begins with, as `title` of a chart, "" for any. */
export interface Said {
  readonly of: string;
  readonly words: string;
}
const wordsIn = (text: string): string[] => readIn(text).flatMap((w) => w.toLowerCase().match(/[\p{L}\p{M}\p{N}]+/gu) ?? []);
const letters = (text: string): string => wordsIn(text).join("");

/** Lines of a file in which words are looked for: thousands of cells, each by itself, as fast as a few lines. */
export class Lines {
  readonly #lines: readonly { readonly text: string; readonly letters: string }[];
  readonly #whole: ReadonlySet<string>;
  constructor(texts: readonly string[]) {
    this.#lines = texts.flatMap((t) => t.split("\n")).map((text) => ({ text: text.trimStart(), letters: letters(text) }));
    this.#whole = new Set(this.#lines.map((l) => l.letters));
  }
  /** The words that the nearest of the lines has not; none where one has them all. */
  without({ of, words }: Said): readonly string[] {
    const wanted = wordsIn(words);
    const own = wanted.join("");
    const lines = of === "" ? this.#lines : this.#lines.filter((l) => l.text.startsWith(of));
    if (own === "" || (of === "" && this.#whole.has(own)) || lines.some((l) => l.letters.includes(own))) return [];
    let least: readonly string[] = wanted;
    for (const { text } of lines) {
      const left = wordsIn(text);
      const out = wanted.filter((w) => {
        const at = left.indexOf(w);
        if (at >= 0) left.splice(at, 1);
        return at < 0;
      });
      if (out.length < least.length) least = out;
      if (out.length === 0) break;
    }
    return least;
  }
}

/** For an edit the lines of its changes, and of those that no edit asked for. `editsOf`: the edits of a change. */
export function linesBy<C>(changes: readonly C[], editsOf: (c: C, k: number) => readonly number[], linesOf: (c: C) => readonly string[]): (edit: number) => Lines[] {
  const by = new Map<number | null, string[]>();
  changes.forEach((c, k) => {
    const edits = editsOf(c, k);
    for (const edit of edits.length === 0 ? [null] : edits) {
      const own = by.get(edit) ?? [];
      for (const line of linesOf(c)) own.push(line);
      by.set(edit, own);
    }
  });
  const followed = new Lines(by.get(null) ?? []);
  return (edit) => [new Lines(by.get(edit) ?? []), followed];
}

/** The edits of whose words some stand in none of the lines they may stand in, each with those of its first such line. */
export function unsaid(edits: Iterable<{ readonly edit: number; readonly said: readonly Said[]; readonly there: readonly Lines[] }>): Refusal[] {
  const out: Refusal[] = [];
  for (const { edit, said, there } of edits) {
    const words = said.values().map((s) => there.map((l) => l.without(s)).reduce((a, b) => (b.length < a.length ? b : a))).find((lost) => lost.length > 0);
    if (words !== undefined)
      out.push({ edit, code: "words_lost", said: `The file would not have ${words.slice(0, 5).map((w) => `"${w}"`).join(", ")} where this edit puts ${words.length === 1 ? "it" : "them"}, and nothing would say so. That is a fault of ao and not of the edit.`, words });
  }
  return out;
}

type Fields = Readonly<Record<string, unknown>>;
/** Whether an edit gives cells to a row or a column of which another edit of the call takes one out: its words went with it. */
export function losesCells(edit: unknown, all: readonly (readonly [number, unknown])[]): boolean {
  const e = edit as Fields;
  const has = (what: string): boolean => all.some(([, x]) => what in (x as object));
  return ("columnAfter" in e && has("remove")) || (typeof e.text === "string" && e.text.trimStart().startsWith("|") && has("removeColumn"));
}
const texts = (x: unknown): string[] => (typeof x === "string" ? [x] : Array.isArray(x) ? x.flatMap(texts) : []);
const linesIn = (x: unknown): Said[] => texts(x).flatMap((t) => t.split("\n")).map((words) => ({ of: "", words }));

/** What a chart says, each thing by what it is. */
const chartSaid = ({ title, categories, series }: Fields): Said[] => [
  ...texts(title).map((words) => ({ of: "title", words })),
  ...(Array.isArray(categories) ? [{ of: "categories", words: texts(categories).join(" ") }] : []),
  ...(Array.isArray(series) ? (series as readonly Fields[]).map((s) => ({ of: "series", words: texts(s.name).join("") })) : []),
];
/** The same as lines of the file made, for an edit that gives a chart as data. */
export const chartLines = (charts: readonly object[]): Lines => new Lines(charts.flatMap((c) => chartSaid(c as Fields)).map(({ of, words }) => `${of} ${words.replaceAll("\n", " ")}`));

/** The lines of words that an edit brings. `line`: the words alone of a line in the notation of `read`; "" for none that a reader sees. */
export function broughtBy(edit: unknown, line: (text: string) => Said): Said[] {
  const e = edit as Fields;
  if ("chart" in e) return chartSaid(e);
  if ("comment" in e || "answer" in e || "reword" in e) return linesIn("cell" in e ? e.comment : "words" in e ? e.words : e.text);
  return [
    ...[...linesIn(e.text), ...linesIn(e.caption)].map((l) => line(l.words)),
    ...linesIn(e.words),
    ...linesIn(e.values),
    ...("cell" in e || "field" in e ? linesIn(e.value) : []),
    ...("renameSheet" in e ? linesIn(e.to) : []),
    // Of rows that are put in `once` those that the list has already are passed over, and a note says which.
    ...("once" in e || !Array.isArray(e.rows) ? [] : (e.rows as readonly object[]).flatMap((r) => linesIn(Object.values(r)))),
    ...(Array.isArray(e.edits) ? (e.edits as readonly unknown[]).flatMap((x) => broughtBy(x, line)) : []),
  ];
}
