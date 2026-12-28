// The words that a chart said and says no more, and where a text still has them: whoever takes a name out of a chart is
// told of the places beside it that keep it, its alternative text and the workbook behind it.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { partXml } from "../opc/index.ts";
import { readChart } from "./read.ts";
import { chartTextItems, type ChartTextItem } from "./texts.ts";

/** What a chart's part says, each text by its place; none for a part that does not read as a chart. */
export function chartWords(doc: OpenDocument, part: PartName): readonly ChartTextItem[] {
  const x = partXml(doc, part);
  const read = x?.ok === true ? readChart(x.xml.tokens) : null;
  return x?.ok !== true || read === null || read.ex ? [] : chartTextItems(x.xml.tokens, read);
}

const WORD = /[\p{L}\p{M}\p{N}]+/gu;

/** The words of the texts `old` that stand in none of `now`. A figure, and a letter alone, is none. */
export function goneWords(old: readonly string[], now: readonly string[]): ReadonlySet<string> {
  const still = new Set(now.flatMap((t) => t.match(WORD) ?? []));
  return new Set(old.flatMap((t) => t.match(WORD) ?? []).filter((w) => !still.has(w) && /\p{L}{2}/u.test(w)));
}

/** The stretches of a text that are of these words, "Boats of Weston"; small words alone, as "of", are none. */
export function stretchesLeft(text: string, gone: ReadonlySet<string>): string[] {
  const upper = new Set([...gone].map((w) => w.toUpperCase()));
  const runs: { from: number; to: number }[] = [];
  for (const m of text.matchAll(WORD)) {
    const [from, to, last] = [m.index, m.index + m[0].length, runs.at(-1)];
    if (!gone.has(m[0]) && !(m[0].length > 2 && upper.has(m[0]))) continue;
    if (last !== undefined && /^[ \u00a0'’&.-]{1,3}$/u.test(text.slice(last.to, from))) last.to = to;
    else runs.push({ from, to });
  }
  return [...new Set(runs.map((r) => text.slice(r.from, r.to)).filter((t) => (t.match(WORD) ?? []).some((w) => /\p{Lu}/u.test(w) || w.length > 3)))];
}
