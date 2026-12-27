// The words of a Word table that a column is too narrow for and Word breaks inside the word, said by the save that left
// them so and by ao look: the column and its width, the word with its letters on each line, and the widths that keep
// every word whole. What stands of the work's own at its end is handed over from the record of the file's faults. A
// table wider than its page is said with widths that fit it (wide-tables.ts), so its words are not said beside it.
import type { BrokenTable, BrokenWord } from "@agentic-office/service/core";
import type { LineAt } from "@agentic-office/contracts/folder";
import { widthsWord } from "@agentic-office/contracts/marks";
import type { BodyLine } from "./page-lines.ts";
import type { StillFault } from "./still-faults.ts";
import { tableAnchor, wideIn, type BodyTables } from "./wide-tables.ts";

/** At most this many words of a table are said; the rest are counted. */
const SHOWN = 6;

/** A piece of a place that a program fills in, "{d.fee}" or "<<name>>": nobody reads it as it stands. */
const FILLED = /[{}]|<<|>>/u;

const pt = (points: number): string => `${Math.round(points)} pt`;

/** The tables of `now` with the words `was` did not hold broken; none for a table that is wider than its page. */
export function madeBroken(now: BodyTables, was: () => BodyTables): BrokenTable[] {
  const narrow = now.broken.filter((t) => !now.wide.some((w) => w.at === t.at));
  if (narrow.length === 0) return [];
  const had = was().broken.flatMap((t) => t.words.map((w) => w.word));
  return narrow.flatMap((t) => {
    const words = t.words.filter((w) => !FILLED.test(w.word)).filter((w) => {
      const at = had.indexOf(w.word);
      if (at >= 0) had.splice(at, 1);
      return at < 0;
    });
    return words.length === 0 ? [] : [{ ...t, words }];
  });
}

/** What a reader sees, after "its" or "the table's". */
export function brokenSeen(t: BrokenTable): string {
  const [w, ...more] = t.words as [BrokenWord, ...BrokenWord[]];
  const rest = Array.from(w.word).slice(Array.from(w.first).length).join("");
  const others = more.slice(0, SHOWN - 1).map((x) => `"${x.word}" in column ${x.column}`);
  const over = more.length - others.length;
  const so = others.length === 0 ? "" : `; so too ${[...others, ...(over > 0 ? [`${over} more`] : [])].join(", ")}`;
  return `column ${w.column}, ${pt(t.columns[w.column - 1] ?? 0)} wide, is narrower than "${w.word}", which Word breaks into "${w.first}" and "${rest}"${so}`;
}

const wayOf = (t: BrokenTable): string =>
  t.widths === null
    ? `its longest words need ${pt(t.needs)} side by side and the page's text is ${pt(t.text)}: smaller words, or its columns in two tables, keep them whole`
    : `[${widthsWord([...t.widths])}] in place of its line's widths keeps every word whole`;

/** The receipt's lines for the words that the save from `was` left broken. */
export function savedBroken(
  was: Uint8Array,
  now: BodyTables,
  lines: readonly BodyLine[],
  lineOf: (anchor: string) => LineAt | null,
): string[] {
  const made = madeBroken(now, () => wideIn(was)).map((t) => {
    const anchor = tableAnchor(lines, t.at, now.tables);
    const at = anchor === null ? null : lineOf(anchor);
    const name = at === null ? `table ${t.at + 1} of the body` : `${at.file} line ${at.line}: the table`;
    return `- ${name}'s ${brokenSeen(t)}: ${wayOf(t)}.`;
  });
  return made.length === 0 ? [] : ["Words a narrow column breaks, as saved:", ...made];
}

/** The words of `now` that the session left broken. `seed`: the file as the session first laid it out. */
export function brokenLeft(
  seed: Uint8Array | null,
  now: BodyTables,
  lines: readonly BodyLine[],
  lineOf: (anchor: string) => LineAt | null,
): StillFault[] {
  if (seed === null) return [];
  return madeBroken(now, () => wideIn(seed)).map((t) => {
    const anchor = tableAnchor(lines, t.at, now.tables);
    const at = anchor === null ? null : lineOf(anchor);
    return {
      key: `broken ${anchor ?? t.at}`,
      at: at === null ? `table ${t.at + 1} of the body` : `${at.file} line ${at.line}, the table`,
      seen: `its ${brokenSeen(t)}`,
      fix: wayOf(t),
      rank: 2,
      named: true,
      line: `the table's ${brokenSeen(t)}: ${wayOf(t)}.`,
    };
  });
}

/** The look's notes on the words of `now` that the session left broken. */
export function lookBroken(seed: Uint8Array | null, now: BodyTables, lines: readonly BodyLine[]): string[] {
  if (seed === null) return [];
  return madeBroken(now, () => wideIn(seed)).map((t) => {
    const anchor = tableAnchor(lines, t.at, now.tables);
    return `${anchor === null ? `table ${t.at + 1}` : `table {${anchor}}`}: its ${brokenSeen(t)}: ${wayOf(t)}.`;
  });
}
