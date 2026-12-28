// Whether Excel reads a number format, ECMA-376 Part 1, 18.8.31. A file with one that it does not read is mended as a
// whole when it is opened, so none is written.
import { formatProblem } from "@agentic-office/service/core/sheet-ops";

const LONGEST = 255;
/** What stands in brackets: a colour, a condition, a currency or a country, hours beyond a day, and digits of other scripts. */
const BRACKETS = /^(?:black|blue|cyan|green|magenta|red|white|yellow|colou?r ?\d{1,2}|(?:[<>]=?|=|<>)-?\d+(?:\.\d+)?|\$[^\]]*|h+|m+|s+|dbnum\d|natnum\d+)$/iu;
/** Quoted words, a sign after a backslash, a blank as wide as a sign, and a sign that fills the cell. */
const WRITTEN = /"[^"]*"|\\.|_.|\*./gsu;
const DATE_OR_TIME = /[ymdhs]/iu;

/** Why Excel does not read the format, as what it has; null where it does. */
export function formatUnread(format: string): string | null {
  const problem = formatProblem(format);
  if (problem !== null) return problem.problem;
  if (format.length > LONGEST) return `it has ${format.length} characters, and Excel takes ${LONGEST}`;
  if (/\p{Cc}/u.test(format)) return "a sign that does not show";
  const bare = format.replace(WRITTEN, " ");
  const odd = [...bare.matchAll(/\[([^\]]*)\]/gu)].find((m) => !BRACKETS.test(m[1] ?? ""));
  if (odd !== undefined) return `"${odd[0]}" is no colour, condition or country`;
  const signs = bare.replace(/\[[^\]]*\]/gu, " ").replace(/\bgeneral\b|am\/pm|a\/p/giu, " ").replace(/(?<=[0#?.])e[+-](?=[0#?])/giu, " ");
  for (const [word] of signs.matchAll(/\p{L}+/gu)) {
    // Beside a day or a time, "e", "g" and "b" are the year and the age of other calendars.
    const own = DATE_OR_TIME.test(signs) ? /^[ymdhsegb]+$/iu : /^$/u;
    if (!own.test(word)) return `the word "${word}" is not in quotes`;
  }
  return null;
}
