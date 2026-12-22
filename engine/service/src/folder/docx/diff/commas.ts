// Look words typed with commas between them, "12 pt before, 3 pt after", as other tools write a look, where the folder
// parts them by " · ".

/**
 * The words commas part in `word` where `known` reads each, a font's name and its size one of them, "Georgia, 14 pt";
 * else `word` whole, as a style's name with a comma is, or tab stops or a table's widths, whose commas are their own.
 */
export function atCommas(word: string, known: (w: string) => boolean): string[] {
  const [first = "", second = "", ...more] = word.split(",").map((w) => w.trim());
  if (second === "") return [word];
  const face = !known(first) && /^\d/u.test(second);
  const parts = face ? [`${first} ${second}`, ...more] : [first, second, ...more];
  return parts.every((w) => known(w) && !/^(?:tabs|widths) /u.test(w)) ? parts : [word];
}
