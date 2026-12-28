// What a new line of a slide may be. A line whose form no slide takes, or whose facts its piece does not, is told with
// its likes in one entry that names every such word, and once under them all stands the list of the forms there are,
// each as a line that a save writes.
import { and } from "@agentic-office/service/ao";
import { q, type At, type Problem } from "./change.ts";

/** Words of a new line that a save does not take: facts of a piece, `of` its name; null for the words the line starts with. */
export interface Untaken {
  readonly words: readonly string[];
  readonly of: string | null;
  /** What is said of the line where the file has no other like it: the line to write in its place. */
  readonly alone?: string;
}

/** So many words an entry names; the lines of the rest are named with theirs. */
const NAMED = 6;

function whyOf({ words, of }: Untaken): string {
  const each = [...new Set(words)].map(q);
  const some = each.length > NAMED ? [...each.slice(0, NAMED), `${each.length - NAMED} more`] : each;
  const no = of === null ? ["form a slide takes here", "forms a slide takes here"] : [`fact a new ${of} takes`, `facts a new ${of} takes`];
  return each.length === 1 ? `${each[0] ?? ""} is no ${no[0] ?? ""}` : `${and(some)} are no ${no[1] ?? ""}`;
}

/** The problem of a new line for the words of it that none takes. */
export const untaken = (at: At, words: readonly string[], of: string | null = null, alone?: string): Problem => ({
  at,
  why: whyOf({ words, of }),
  untaken: { words, of, ...(alone === undefined ? {} : { alone }) },
});

/** The problems, those of a file for words that one kind of new line does not take in the same words, which name all of them. */
export function untakenOnce(problems: readonly Problem[]): Problem[] {
  const keyOf = (p: Problem): string => JSON.stringify([p.at.file, p.untaken?.of]);
  const by = Map.groupBy(problems.filter((p) => p.untaken !== undefined), keyOf);
  return problems.map((p) => {
    if (p.untaken === undefined) return p;
    const like = by.get(keyOf(p)) ?? [];
    if (like.length === 1 && p.untaken.alone !== undefined) return { at: p.at, why: p.untaken.alone, ...(p.holds === undefined ? {} : { holds: p.holds }) };
    return { ...p, why: whyOf({ words: like.flatMap((x) => x.untaken?.words ?? []), of: p.untaken.of }) };
  });
}

/** The forms of a new line, each as lines that a save writes as they stand, the arrow's ends the slide's own pieces. */
export const NEW_LINES = `text box · x 1.00 y 2.00 w 4.00 h 0.50 · text 18 pt: words
rectangle · x 1.00 y 2.00 w 2.50 h 1.00 · fill accent1: words
picture · x 1.00 y 2.00 w 3.00 h 2.00: photo.png
  alt: what it shows
table · x 1.00 y 2.00 w 6.00 h 1.00
  | Name | Cost |
  | Rope | 40 |
chart column · x 1.00 y 2.00 w 6.00 h 3.00
  categories: A · B
  series "Cost": 10 · 20
drawing "Name" · x 1.00 y 2.00 w 1.00 h 1.00
  <circle cx="36" cy="36" r="30" fill="accent1"/>
  alt: what it shows
pieces · row
  - heading: words
  - heading: words
arrow from {a1b2c3} to {d4e5f6}`;

/** What the forms leave unsaid: other shapes, bullets, any drawing, and what a text box's or shape's line takes. */
const MORE = [
  "`rounded rectangle`, `oval`, `chevron` and PowerPoint's other shapes go by their names, `line` and `arrow` with a box run through it from corner to corner, bullets and paragraphs under a text box or shape as `- words`; every other figure or icon is a `drawing`, SVG in points.",
  "After its box a text box or shape takes `text 18 pt`, `font Georgia`, `centered`, `anchored middle`, `line 1.2`, `6 pt after`, `words RRGGBB`, `fill RRGGBB`, `outline 1 pt RRGGBB` and `link https://…`; a colour is six hex digits or accent1.",
];

/** The list under the lines not written: what a new line of a slide may be. */
export const newLines = (): string[] => [
  "A new line of a slide starts at the left edge as one of these, its box in inches from the slide's top left corner:",
  ...NEW_LINES.split("\n").map((l) => `  ${l}`),
  ...MORE,
];
