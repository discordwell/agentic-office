// The letters of a page a second reader misses: those its fonts have no shape for there, which it leaves blank, and
// those it takes for others, which are copied and found as something else. Counted a letter at a time, as the two
// readers give a page's words in orders of their own; a letter it alone finds, as one drawn twice, is no matter.
import type { SecondLetters } from "@agentic-office/contracts";

/** One page as both read it. */
export interface TwoReads {
  readonly first: string;
  readonly second: SecondLetters;
}
/** The letters, each once, that a change of a page's words left blank or read as others in the second reader. */
export interface Missed {
  readonly blank: string;
  readonly other: string;
}

type Counts = ReadonlyMap<string, number>;

/** PDFium reads the hyphen a line ends in as this. */
const LINE_HYPHEN = "\u0002";

function countsOf(text: string): Counts {
  const counts = new Map<string, number>();
  for (const c of text.replaceAll(LINE_HYPHEN, "-").normalize("NFKC"))
    if (!/[\p{C}\p{Z}\p{M}\s]/u.test(c)) counts.set(c, (counts.get(c) ?? 0) + 1);
  return counts;
}

/** The letters there are more of in `a` than in `b`, with how many more. */
const over = (a: Counts, b: Counts): Counts =>
  new Map([...a].flatMap(([c, n]) => (n > (b.get(c) ?? 0) ? [[c, n - (b.get(c) ?? 0)] as const] : [])));

const sum = (c: Counts): number => [...c.values()].reduce((n, k) => n + k, 0);
const each = (c: Counts): string => [...c.keys()].join("");

const missedOn = (r: TwoReads): { blank: Counts; other: Counts } => ({
  blank: countsOf(r.second.blank),
  other: over(countsOf(r.first), countsOf(r.second.text)),
});

/** The letters of a text a page shows, each once, with no blanks among them. */
export const lettersIn = (text: string): string => each(countsOf(text));

/** Whether the second reader shows and reads every letter of a page. */
export function missesNone(r: TwoReads): boolean {
  const { blank, other } = missedOn(r);
  return blank.size + other.size === 0;
}

/**
 * What it misses of a page that it did not miss before; null for nothing. A letter blank more often than before is
 * new. Letters read as others count together: a figure changed in a font it reads otherwise throughout is no worse.
 */
export function newlyMissed(before: TwoReads, after: TwoReads): Missed | null {
  const [was, now] = [missedOn(before), missedOn(after)];
  const blank = each(over(now.blank, was.blank));
  const other = sum(now.other) > sum(was.other) ? each(over(now.other, was.other)) : "";
  return blank + other === "" ? null : { blank, other };
}
