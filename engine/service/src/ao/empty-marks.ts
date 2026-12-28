// `****`, what is left where bold words are taken out from between their marks: it marks nothing and goes from the lines
// somebody typed. Four stars that the document has itself, as after a hotel's name, or that stand for figures, as in
// "**** 1234", stay.
import { breaksOf, matchText } from "@agentic-office/contracts/marks";
import { linesSaid } from "./typed-rows.ts";

const FOUR = /(?<![\\*])\*{4}(?!\*)/gu;
/** Stars for a count, a hotel's or a rating's beside the words: a text with these means its four as well. */
const RATED = /(?<=[^\s|] )(?:\*{3}|\*{5})(?= *(?:$|\|))|hotel[^|*]*\*{4}(?!\*)/iu;
/** What stands before or after stars for the figures of a card's or an account's number. */
const FIGURES = { before: /\*[ -]?$/u, after: /^[ -]?(?:\*|\d{4}(?!\d))/u };

/** Whether the four stars at `at` pair with no others: with them gone the words are the same but for them. */
function marksNothing(part: string, at: number): boolean {
  if (FIGURES.before.test(part.slice(0, at)) || FIGURES.after.test(part.slice(at + 4))) return false;
  const shown = (t: string): number => matchText(breaksOf(t)).length;
  return shown(part) - shown(part.slice(0, at) + part.slice(at + 4)) === 4;
}

/** The text without each `****` that marks nothing, and without the space it leaves beside another. */
function withoutEmpty(part: string): string {
  for (const m of part.matchAll(FOUR)) {
    if (!marksNothing(part, m.index)) continue;
    const [before, after] = [part.slice(0, m.index), part.slice(m.index + 4)];
    const beside = before === "" || before.endsWith(" ") ? after.replace(/^ /u, "") : after;
    return withoutEmpty(beside.trim() === "" ? before.trimEnd() : before + beside);
  }
  return part;
}

/** `lines` with no `****` that marks nothing in those `typed` names, and which lines held one; `held`: the text the file had. */
export function emptyMarksOut(
  lines: readonly string[],
  typed: (line: string) => boolean,
  held: string,
): { readonly lines: readonly string[]; readonly at: readonly number[] } {
  const at: number[] = [];
  if (held.replaceAll("\\*", "*").includes("****") || lines.some((l) => typed(l) && RATED.test(l))) return { lines, at };
  const out = lines.map((l, k) => {
    if (!l.includes("****") || !typed(l)) return l;
    const next = l
      .split(/(`[^`]*`| \| )/u)
      .map((part, i) => (i % 2 === 1 ? part : withoutEmpty(part)))
      .join("");
    if (next !== l) at.push(k + 1);
    return next;
  });
  return { lines: out, at };
}
/** What a receipt says of them. */
export const emptySaid = (at: readonly number[]): string => `\`****\` on ${linesSaid(at)} marks no words and is left out; for the stars themselves, type \`\\*\\*\\*\\*\``;
