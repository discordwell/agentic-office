// A number format as a line types it, made the code Excel reads (ECMA-376 Part 1, 18.8.31): letters that are no code of
// Excel's beside a number's places, `0.0 kg`, go in quotes, as Excel puts them when the format is typed there, since a
// file that holds them bare is one Excel mends on opening; a kind of number named by its word, `percent`, is its code.

/** A kind of number by its name, and its code. */
const NAMED: Readonly<Record<string, string>> = {
  general: "General",
  percent: "0%",
  percentage: "0%",
  text: "@",
  integer: "0",
  whole: "0",
  "whole number": "0",
  thousands: "#,##0",
  comma: "#,##0",
};
/** Those that leave a choice open, and a code for each to write. */
const OPEN: Readonly<Record<string, string>> = {
  currency: "`number $#,##0.00`, with your currency's sign in place of $",
  money: "`number $#,##0.00`, with your currency's sign in place of $",
  accounting: "`number $#,##0.00_);($#,##0.00)`, with your currency's sign in place of $",
  date: "`number d mmm yyyy`, or `number yyyy-mm-dd`",
  time: "`number h:mm`, or `number h:mm AM/PM`",
};

/** Words of a test of what a cell holds, `between 0 and 100`, which are no unit beside a number's places. */
const TEST = /^(?:between|from|less|more|greater|over|under|above|below|at (?:least|most)|not) /iu;

/** A quoted text, a bracketed part, a character taken as it is, a width or a fill, letters, places, or any other. */
const PARTS = /"[^"]*"|\[[^\]]*\]|\\.|[_*].|AM\/PM|A\/P|General|E[+-]|[A-Za-z]+|[0#?]|./giu;
const DATES = /^(?:d{1,4}|m{1,5}|y{1,4}|h{1,2}|s{1,2}|e{1,4}|g{1,3}|b{2,4})+$/iu;
const LETTERS = /^[a-z]+$/iu;
const KNOWN = /^(?:AM\/PM|A\/P|General|E[+-])$/iu;

/** One section's text, its letters that are no code in quotes; null where it says nothing Excel reads. */
function section(text: string): string | null {
  const parts: readonly string[] = text.match(PARTS) ?? [];
  const letters = parts.filter((p) => LETTERS.test(p) && !KNOWN.test(p));
  const number = parts.some((p) => /^[0#?]$/u.test(p));
  // A date's letters stand before any place of a number, which its seconds alone have: ss.00.
  const first = parts.findIndex((p) => /^[0#?]$/u.test(p) || (LETTERS.test(p) && !KNOWN.test(p)));
  const dated = letters.some((p) => DATES.test(p)) && !/^[0#?]$/u.test(parts[first] ?? "");
  const plain = (p: string): boolean => KNOWN.test(p) || !LETTERS.test(p) || (dated && DATES.test(p));
  if (letters.some((p) => !plain(p)) && !number && !dated && !parts.includes("@")) return null;
  const out: string[] = [];
  for (const [i, p] of parts.entries()) {
    if (plain(p)) {
      out.push(p);
      continue;
    }
    // The space before a unit goes in the quotes with it, as Excel shows it.
    const space = out.at(-1) === " " && i > 1 ? " " : "";
    if (space !== "") out.pop();
    out.push(`"${space}${p}"`);
  }
  return out.join("").replaceAll('""', "");
}

/** The sections of a code, a `;` in quotes or brackets aside. */
function sectionsOf(code: string): string[] {
  const out = [""];
  for (const p of code.match(PARTS) ?? []) {
    if (p === ";") out.push("");
    else out[out.length - 1] += p;
  }
  return out;
}

export type NumberCode = { readonly code: string } | { readonly why: string };

/** The code Excel reads for what a line types after `number`, or why it is none. */
export function numberCode(typed: string): NumberCode {
  const word = typed.trim().toLowerCase();
  const named = NAMED[word];
  if (named !== undefined) return { code: named };
  const open = OPEN[word];
  if (open !== undefined) return { why: `"number ${typed}" names a kind of number, not its code: write ${open}` };
  if (TEST.test(word))
    return { why: `"number ${typed}" says what a cell may hold, which no line sets for numbers: a format is its code, \`number #,##0.00\`` };
  // A quote left open is the format check's to name.
  if ((typed.replace(/\\./gu, "").match(/"/gu)?.length ?? 0) % 2 === 1) return { code: typed };
  const made = sectionsOf(typed).map(section);
  if (made.includes(null))
    return { why: `"number ${typed}" is no number format code: write one as \`number #,##0.00\`, \`number 0%\` or \`number d mmm yyyy\`` };
  return { code: made.join(";") };
}
