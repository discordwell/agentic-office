// The form of a list's number, by its text: "Appendix A" and "Appendix C" have one, "Schedule 2" and "SCHEDULE 3" one,
// "A1" and "B12" one.

const PARTS = /[A-Za-z]+|[0-9]+|[^A-Za-z0-9]+/gu;
const ROMANS = /^[IVXLCDM]{2,}$|^[ivxlcdm]{2,}$/u;
const escaped = (s: string): string => s.replace(/[\\^$.*+?()[\]{}|/]/gu, "\\$&");
const anyCase = (word: string): string =>
  [...word].map((c) => `[${c.toUpperCase()}${c.toLowerCase()}]`).join("");

/** What stands for one part of a number's text: a figure, a letter or roman numeral that counts, a word, a sign. */
function partForm(part: string, counts: boolean): string {
  if (/^[0-9]/u.test(part)) return "[1-9][0-9]{0,2}";
  if (/^[A-Za-z]/u.test(part)) {
    if (!counts) return anyCase(part);
    return part === part.toUpperCase() ? "(?:[IVXLCDM]+|[A-Z])" : "(?:[ivxlcdm]+|[a-z])";
  }
  return part.trim() === "" ? "[ \\u00a0]+" : escaped(part);
}

/** A number's text without the sign that ends it: "Appendix A", "2.1", "(a". */
export const unended = (label: string): string => label.trim().replace(/[^\p{L}\p{N}]+$/u, "");
export const partsOf = (label: string): readonly string[] => unended(label).match(PARTS) ?? [];

/** A number's text as the pattern of any number of its list and level. */
export function formOf(label: string): string {
  const parts = partsOf(label);
  const figure = parts.some((p) => /^[0-9]/u.test(p));
  const counts = (p: string): boolean => p.length === 1 || (!figure && ROMANS.test(p));
  return parts.map((p) => partForm(p, counts(p))).join("");
}

/** Whether two numbers' texts are of one form, as "Appendix A" and "Appendix C" are, whatever sign ends them. */
export const sameNumberForm = (label: string, other: string): boolean =>
  new RegExp(`^${formOf(label)}$`, "u").test(unended(other));
