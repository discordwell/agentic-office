// The word a paragraph leaves alone at the foot of a narrow box: one word on its last line, at most half as long as the
// longest line above it, as "Tenders for / the piles sent / out" ends. A last line of one long word, or of two, reads
// as a line of its own in a column two or three words wide. A line break the words hold (↵) is in no line's count
// (lines.ts).

/** A paragraph of fewer words breaks as it may. */
const WORDS = 4;

/** The lines a layout laid `text` on, `counts` characters each, without the spaces they end with. */
export function laidLines(text: string, counts: readonly number[]): string[] {
  const chars = Array.from(text);
  let at = 0;
  return counts.map((n) => {
    if (chars[at] === "↵") at++;
    const line = chars.slice(at, at + n).join("");
    at += n;
    return line.trim();
  });
}

const wordsIn = (s: string): number => s.split(/[\s↵]+/u).filter((w) => w !== "").length;

/** The one short word `text` ends with on a line of its own, laid on lines of `counts` characters; null for none. */
export function shortEnd(text: string, counts: readonly number[]): string | null {
  if (counts.length < 2 || wordsIn(text) < WORDS) return null;
  const lines = laidLines(text, counts);
  const last = lines.at(-1) ?? "";
  const longest = Math.max(...lines.map((l) => Array.from(l).length));
  return last !== "" && !/\s/u.test(last) && Array.from(last).length * 2 <= longest ? last : null;
}
