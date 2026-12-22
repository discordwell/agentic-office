// A word a layout breaks inside itself: a line that ends and the next that starts within one word, as a word wider
// than its box breaks. A line may end after a hyphen, a dash or a slash, which is no break inside a word. A line break
// the words themselves hold (↵) is in no line's count (lines.ts): the line ends there by the writer's hand, and the
// words either side of it are two words. A script written with no spaces between its words breaks between any two of
// its characters, or where a dictionary says, so a break there tells nothing.

const NO_SPACES =
  /[\p{scx=Han}\p{scx=Hira}\p{scx=Kana}\p{scx=Bopo}\p{scx=Hang}\p{scx=Thai}\p{scx=Laoo}\p{scx=Khmr}\p{scx=Mymr}]/u;

/** The first word of `text` its lines, `counts` characters each, break inside; null where every break falls between words. */
export function brokenWord(text: string, counts: readonly number[]): string | null {
  const chars = Array.from(text);
  const inWord = (c: string | undefined): boolean => c !== undefined && c !== "↵" && /\S/u.test(c);
  let at = 0;
  for (const n of counts.slice(0, -1)) {
    at += n;
    if (chars[at] === "↵") {
      at++;
      continue;
    }
    const [before, after] = [chars[at - 1], chars[at]];
    if (!inWord(before) || !inWord(after) || /[-‐‑–—/]/u.test(before ?? "")) continue;
    if (NO_SPACES.test(`${before ?? ""}${after ?? ""}`)) continue;
    let [from, to] = [at, at];
    while (from > 0 && inWord(chars[from - 1])) from--;
    while (to < chars.length && inWord(chars[to])) to++;
    return chars.slice(from, to).join("").replace(/^[("'“‘]+|[)"'”’.,;:!?]+$/gu, "");
  }
  return null;
}
