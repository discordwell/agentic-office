// The marks of Markdown, the codes of a program and the values it wrote out for itself that stand as words in a Word file:
// a line a kind, with the words that show it. What the old file showed is its owner's.
import { cut, isOwnMark, markupIn, type Finding, type Markup, type MarkupKind } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

const NAMED = 3;

export const MENDS: Readonly<Record<MarkupKind, string>> = {
  markdown: "Give the words the look the marks mean, bold, a heading, a table or a link, and take the marks out",
  codes: 'Write what each stands for, a new line for \\n, "&" for &amp;',
  values: "Write what a reader would, the items of a list without its brackets and quotes, a day as a date",
  midnights: "Write each day as a reader would, without that time",
  empty: "Write the value there, or leave the cell empty",
  emptied: "Take them out",
  style: "Give the line that style or look, and take the mark out",
  digits: "Round each as the figures round it are, a whole amount without its .0",
  places: "Write what each was to show, or, if somebody is to fill it in, name that in your reply",
  garbled: 'Write the letters that were meant, é where "Ã©" stands and ’ where "â€™" does: read the text again in the encoding it was written in (Python: encoding="utf-8", or "cp1252" where "\ufffd" stands)',
};
/** What stands in the words where one is left. */
export const LEFT: Readonly<Record<MarkupKind, string>> = {
  markdown: "Markdown's marks",
  codes: "a program's codes",
  values: "values as a program writes them",
  midnights: "midnights that a program puts behind days",
  empty: "a program's word for no value",
  emptied: "marks for bold words that are gone",
  style: "marks of ao's for a line's style or look",
  digits: "figures as a program holds them",
  garbled: "letters read in the wrong encoding",
  places: "places that a script was to fill in",
};
const seenIn = (kind: MarkupKind, named: string, n: number): string =>
  kind === "empty" ? `${n === 1 ? "a cell shows" : `${n} cells show`} ${named}, ${LEFT[kind]}` : `${LEFT[kind]} stand in the words: ${named}`;

export function namedMarkup(all: readonly Markup[]): string {
  const words = [...new Set(all.map((m) => m.words))];
  const more = words.length - NAMED;
  return `${words.slice(0, NAMED).map((w) => `"${cut(w, 40)}"`).join(", ")}${more > 0 ? ` and ${more} more` : ""}`;
}

export function markupFindings(at: WordLook): Finding[] {
  const was = at.was === null ? [] : markupIn(at.was);
  const now = markupIn(at.now).filter((m) => !isOwnMark(m, was));
  return [...Map.groupBy(now, (m) => m.kind)].map(([kind, all]) => ({
    key: `markup ${kind}`,
    at: "the text",
    seen: seenIn(kind, namedMarkup(all), all.length),
    fix: MENDS[kind],
    rank: 2,
  }));
}
