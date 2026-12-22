// The hyphen at a line's end: the word's own, as in "long-term", or only the line's, as in "pro-vide", which the next
// line makes whole again. The page draws both alike, so the rest of the file says which: the word stands there with its
// hyphen, or whole. A word that stands nowhere else is judged by its halves, and the receipt names it.
import type { InlineToken } from "@agentic-office/contracts";
import type { OnPage } from "./count.ts";
import { OPEN } from "./seams.ts";
import { plainText } from "./text.ts";
import type { WordBlock } from "./types.ts";

const HYPHENS = /[\u2010\u2011]/gu;

/** The first half of a word English sets in one ("there-fore"), where both halves are words. */
const CLOSED = /^(?:an|any|can|every|here|her|him|it|my|our|some|them|there|when|where|with|your)$/u;
/** The first half of a word that keeps its hyphen, but before an ending ("high-er"). */
const STARTS =
  /^(?:half|high|low|non|self|well|two|three|four|five|six|seven|eight|nine|ten|twenty|thirty|forty|fifty|sixty|seventy|eighty|ninety)$/u;
const ENDING = /^(?:ed|er|est|ing|ish|less|ly|ness)$/u;
/** The second half of a word that keeps its hyphen: no break leaves so little of a word that has none. */
const LITTLE = /^(?:by|in|of|off|on|out|to|up)$/u;

/** The words of a file, and each two that a hyphen joins, but those with an open hyphen. */
interface Known {
  readonly words: ReadonlySet<string>;
  readonly pairs: ReadonlySet<string>;
}

const textsOf = (b: WordBlock): string[] =>
  b.k === "table" ? b.rows.flatMap((r) => r.map((c) => plainText(c.text))) : b.k === "row" ? [...b.cells] : "text" in b ? [plainText(b.text)] : [];

function knownIn(blocks: readonly WordBlock[]): Known {
  const words = new Set<string>();
  const pairs = new Set<string>();
  for (const text of blocks.flatMap(textsOf))
    for (const [word] of text.toLowerCase().replace(HYPHENS, "-").matchAll(/[\p{L}\p{M}\u00ad-]+/gu)) {
      if (word.includes(OPEN)) continue;
      const parts = word.split("-").filter((p) => p !== "");
      parts.forEach((p, k) => {
        words.add(p);
        if (k > 0) pairs.add(`${parts[k - 1]}-${p}`);
      });
    }
  return { words, pairs };
}

/** Whether the hyphen between `before` and `after` is the word's own, and whether the file says so itself. */
function ownHyphen(before: string, after: string, { words, pairs }: Known): { readonly own: boolean; readonly said: boolean } {
  const left = before.split("-").at(-1) ?? "";
  const right = after.split("-")[0] ?? "";
  if (pairs.has(`${left}-${right}`)) return { own: true, said: true };
  if (words.has(left + right)) return { own: false, said: true };
  const own =
    left.length === 1 ||
    // A word with a hyphen besides ("day-to-day") is parted at its hyphens.
    left !== before ||
    right !== after ||
    (!CLOSED.test(left) &&
      ((words.has(left) && words.has(right)) || LITTLE.test(right) || (STARTS.test(left) && !ENDING.test(right))));
  return { own, said: false };
}

/** The blocks with each open hyphen kept, taken off or left to show at a line's end alone, and the words judged by their halves. */
export function settled(blocks: readonly WordBlock[]): { readonly blocks: readonly WordBlock[]; readonly judged: readonly OnPage[] } {
  const known = knownIn(blocks);
  const judged: OnPage[] = [];
  const settle = (tokens: readonly InlineToken[], page: number): readonly InlineToken[] => {
    const all = plainText(tokens);
    if (!all.includes(OPEN)) return tokens;
    const signs = [...all.matchAll(/\u00ad/gu)].map(({ index }): string => {
      const before = /[\p{L}\p{M}-]*$/u.exec(all.slice(0, index))?.[0] ?? "";
      const after = /^[\p{L}\p{M}-]*/u.exec(all.slice(index + 1))?.[0] ?? "";
      const { own, said } = ownHyphen(before.toLowerCase(), after.toLowerCase(), known);
      if (!said) judged.push({ page, text: before + (own ? "-" : "") + after });
      return own ? "-" : said ? "" : OPEN;
    });
    let k = 0;
    return tokens.map((t) => (t.t === "text" ? { ...t, text: t.text.replace(/\u00ad/gu, () => signs[k++] ?? "") } : t));
  };
  const out = blocks.map((b): WordBlock => {
    if (b.k === "table") return { ...b, rows: b.rows.map((r) => r.map((c) => ({ ...c, text: settle(c.text, b.page) }))) };
    return "text" in b ? { ...b, text: settle(b.text, b.page) } : b;
  });
  return { blocks: out, judged };
}
