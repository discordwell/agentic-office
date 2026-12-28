// What the receipt says of an old file and the one made from it: what stands in both alike, and what does not.
import type { DocStands, DocThing, Side, Story } from "./types.ts";
import { wordsApart } from "./words.ts";

export interface Compared {
  /** What is the same in both, "98 words", "2 tables". */
  readonly same: readonly string[];
  /** What the new file lacks or has changed, a line each. */
  readonly apart: readonly string[];
  /** What the new form does not hold, or what stands elsewhere: a sentence each. */
  readonly left: readonly string[];
  /** What was not compared, in a reader's words. */
  readonly unseen: string;
}

export const plural = (n: number, one: string, many = `${one}s`): string => `${n} ${n === 1 ? one : many}`;
export const listed = (xs: readonly string[]): string =>
  xs.length <= 1 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

const SHOWN_WORDS = 12;
export const wordsSaid = (words: readonly string[]): string => {
  const rest = words.length - SHOWN_WORDS;
  const shown = words.slice(0, SHOWN_WORDS).join(" ");
  return `"${shown}"${rest > 0 ? ` and ${plural(rest, "more word")}` : ""}`;
};

const PLACE: Readonly<Record<Story, string>> = {
  text: "its text",
  headers: "its headers and footers",
  notes: "its footnotes and endnotes",
  comments: "its comments",
};
const THINGS: readonly (readonly [DocThing, string])[] = [
  ["tables", "table"],
  ["pictures", "picture"],
  ["objects", "embedded object"],
  ["footnotes", "footnote"],
  ["endnotes", "endnote"],
  ["comments", "comment"],
];

/** Words of `place` one file has and the other has not. */
export function wordsLine(place: string, was: readonly string[], now: readonly string[]): string[] {
  const { gone, come } = wordsApart(was, now);
  return [
    ...(gone.length === 0 ? [] : [`${plural(gone.length, "word")} of ${place}: ${wordsSaid(gone)}`]),
    ...(come.length === 0 ? [] : [`${plural(come.length, "word")} in ${place} that the old file does not hold there: ${wordsSaid(come)}`]),
  ];
}

/** A count that differs: "1 of its 2 pictures", or "3 tables where the old file has 2". */
export function countLine(what: string, was: number, now: number): string[] {
  if (was === now) return [];
  return [now < was ? `${was - now} of its ${plural(was, what)}` : `${plural(now, what)} where the old file has ${was}`];
}

/** What each new file leaves behind: macros, and pictures the old file only links. */
export function leftSaid(was: { readonly macros: boolean; readonly linked: number }, linked: number): string[] {
  const links = Math.max(was.linked, linked);
  return [
    ...(was.macros ? ["Its macros were not carried over and none was run: the old file keeps them."] : []),
    ...(links === 0
      ? []
      : [
          `${plural(links, "picture")} of it ${links === 1 ? "is a link" : "are links"} to a file elsewhere, which ao did not fetch: ${links === 1 ? "it shows" : "they show"} only where that file can be reached.`,
        ]),
  ];
}

/** A header stands in a file once for each kind of page that shows it, so each of its words counts once. */
const once = (story: Story, words: readonly string[]): readonly string[] =>
  story === "headers" ? [...new Set(words)] : words;

const STORIES: readonly Story[] = ["text", "headers", "notes", "comments"];
const SIDES = [
  ["inserted", "tracked insertions"],
  ["deleted", "tracked deletions"],
] as const;

/** The tracked words the old file has, "3 words inserted and 4 words deleted", and the lines on those that differ. */
function trackedSaid(was: DocStands, now: DocStands): { readonly same: string; readonly apart: readonly string[] } {
  const of = (d: DocStands, side: Side): string[] => [...d.tracked[side].text, ...once("headers", d.tracked[side].headers)];
  const same = SIDES.flatMap(([side]) => (of(was, side).length === 0 ? [] : [`${plural(of(was, side).length, "word")} ${side}`]));
  return { same: listed(same), apart: SIDES.flatMap(([side, what]) => wordsLine(`its ${what}`, of(was, side), of(now, side))) };
}

export function docCompared(was: DocStands, now: DocStands): Compared {
  const total = STORIES.reduce((n, s) => n + once(s, was.words[s]).length, 0);
  const words = STORIES.flatMap((s) => wordsLine(PLACE[s], once(s, was.words[s]), once(s, now.words[s])));
  const tracked = trackedSaid(was, now);
  return {
    same: [
      ...(words.length === 0 ? [plural(total, "word")] : []),
      ...THINGS.flatMap(([k, what]) => (was.things[k] > 0 && was.things[k] === now.things[k] ? [plural(was.things[k], what)] : [])),
      ...(tracked.apart.length === 0 && tracked.same !== "" ? [`${tracked.same} as tracked changes`] : []),
    ],
    apart: [...words, ...THINGS.flatMap(([k, what]) => countLine(what, was.things[k], now.things[k])), ...tracked.apart],
    left: leftSaid(was, now.linked),
    unseen: "fonts, spacing, page breaks, which words and rows are hidden, where links lead, the numbers of lists, how text is parted into paragraphs and cells, and page numbers and dates a field works out",
  };
}
