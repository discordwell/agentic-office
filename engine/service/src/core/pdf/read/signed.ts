// Who signed a note, as its /T says. A program that exports a drawing's comments may write the comment's day after the
// name there, and a comma for the time it has none of, `Name, 09/10/26, `: the name is what comes before.
const DATED = /,\s*(\d{1,4}[./-]\d{1,2}[./-]\d{1,4})[\s,]*$/u;

/** The name of a /T, on one line, "" for none, and the day written after it. */
export function signedAs(t: string): { readonly name: string; readonly day: string | null } {
  const line = t.replace(/\s*[\n\r]+\s*/gu, " ");
  return { name: line.replace(DATED, "").trim(), day: DATED.exec(line)?.[1] ?? null };
}
