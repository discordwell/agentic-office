// A new heading of a Word file that is one by its look alone, a bold line in the style of the text, where the file's other
// headings have a heading style: a contents list, Word's navigation pane and a screen reader pass it over. A file that
// had such lines before keeps to its own way.
import { datesIn } from "../stale/dates.ts";
import { clocksIn } from "../stale/in-step.ts";
import { listed, cut, type Finding } from "./things.ts";
import type { ParaPairs, TextPara, WordRead } from "./word-read.ts";
import { wordsOf } from "./word-words.ts";

/** The most words of a heading, and the fewest of the text under it. */
const SHORT = 10;
const TEXT = 8;
/** Headings with a style from which on they are the file's way. */
const HEADINGS = 2;
const NAMED = 3;

const isText = (p: TextPara | undefined): p is TextPara => p !== undefined && p.heading === null && !p.cell && p.label === null && p.body !== null;
const countOf = (p: TextPara): number => p.said.split(" ").filter((w) => w !== "").length;
/** Whether a paragraph is what stands under a heading: some text in the style of the line over it, or the first item of a list. */
const isUnder = (p: TextPara | undefined, line: TextPara): boolean =>
  p !== undefined && p.heading === null && !p.cell && wordsOf(p).some((w) => !w.look.bold) && (p.label !== null || (isText(p) && countOf(p) >= TEXT && p.body?.style === line.body?.style));

/** Whether a paragraph of `paras` is bold from end to end, short, ends with no mark and has its text under it. */
export function byHand(paras: readonly TextPara[], k: number): boolean {
  const [p, next] = [paras[k], paras[k + 1]];
  if (!isText(p) || countOf(p) === 0 || countOf(p) > SHORT || !/^[\p{Lu}\p{N}]/u.test(p.said) || /[.:;,!…]["”’)]?$/u.test(p.said) || !/\p{L}{3}/u.test(p.said)) return false;
  return isUnder(next, p) && wordsOf(p).every((w) => w.look.bold);
}

/** The bold lines with a typed number, "4. What it costs", that head the parts of a file whose own headings have none. */
export function numberedByHand(r: WordRead): ReadonlySet<TextPara> {
  if (r.paras.some((p) => p.heading !== null && (p.label !== null || /^\d/u.test(p.said)))) return new Set();
  const spoken = r.paras.filter((p) => p.said !== "");
  const bold = spoken.filter((p) => isText(p) && /^\d{1,2}(?:\.\d{1,2})*[.):]?\s+\p{L}/u.test(p.said) && wordsOf(p).every((w) => w.look.bold));
  // Where most have their text under them, a longer one is a heading too; where not, they are the items of a list.
  const heads = bold.filter((p) => byHand(spoken, spoken.indexOf(p)));
  return new Set(heads.length * 2 > bold.length ? bold : []);
}

/** Whether a line gives a day or an hour, as one that is bold to be seen does: "The loft is closed on 14 and 15 June". */
const givesDay = (p: TextPara): boolean => datesIn(p.said).length > 0 || clocksIn(p.said).some((c) => c.at > 0);

export function handHeads(was: WordRead, now: WordRead, pairs: ParaPairs): Finding[] {
  const spoken = (read: WordRead): TextPara[] => read.paras.filter((p) => p.said !== "");
  const [old, own] = [spoken(was), spoken(now)];
  const stood = new Set(pairs.to.values());
  const heads = own.filter((p) => p.heading !== null && stood.has(p) && !p.cell);
  if (heads.length < HEADINGS || old.some((_, k) => byHand(old, k))) return [];
  // A bold line over the first heading is the title.
  const made = own.filter((p, k) => !stood.has(p) && byHand(own, k) && !givesDay(p) && p.index > (heads[0]?.index ?? 0));
  const [first] = made;
  if (first === undefined) return [];
  const style = heads.findLast((h) => h.index < first.index)?.body?.style ?? "";
  const one = made.length === 1;
  const names = made.slice(0, NAMED).map((p) => `"${cut(p.said, 40)}"`);
  return [
    {
      key: `hand heads ${made.map((p) => p.said).join("|")}`,
      at: "the text",
      seen: `${made.length > NAMED ? `${names.join(", ")} and ${made.length - NAMED} more` : listed(names)} ${one ? "is a heading" : "are headings"} by ${one ? "its" : "their"} bold alone, where the file's others have a heading's style: a contents list and Word's navigation pane pass ${one ? "it" : "them"} over`,
      fix: `Give ${one ? "it" : "them"} a heading's style, "${style}" as the one over ${one ? "it" : "them"} or that of the level under it, and take the bold off ${one ? "its" : "their"} runs`,
      rank: 2,
    },
  ];
}
