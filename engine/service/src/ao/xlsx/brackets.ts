// Losses in brackets: `$#,##0;($#,##0)` ends a loss with a sign the gains over it do not have, so its digits stand one
// place left of theirs. `_)` ends the gains with a space as wide as that bracket (ECMA-376 Part 1, 18.8.31), as Excel's
// own accounting formats do. The receipt says the format to write where a save's own line gives one without it.
import type { WorkbookModel } from "../../core/sml/index.ts";
import type { SheetEdit } from "./edits.ts";

/** A format's sections, split at each `;` that is no quoted or escaped sign. */
const sectionsOf = (code: string): string[] =>
  (code.match(/(?:"[^"]*"|\\.|[^;"\\])+|;/gsu) ?? []).reduce<string[]>(
    (out, part) => (part === ";" ? [...out, ""] : [...out.slice(0, -1), `${out.at(-1) ?? ""}${part}`]),
    [""],
  );

/** The format with its gains and zeros ended as wide as the bracket of its losses; null where they are, or for another. */
export function bracketsInLine(code: string): string | null {
  const [gain = "", loss = "", zero, ...text] = sectionsOf(code);
  if (!/\(.*[0#?].*\)$/su.test(loss) || /[()]/u.test(gain) || !/[0#?]/u.test(gain)) return null;
  const ended = (s: string): string => (s === "" || /[()]/u.test(s) ? s : `${s}_)`);
  return [ended(gain), loss, ...(zero === undefined ? [] : [ended(zero)]), ...text].join(";");
}

/** The receipt's lines for the bracket formats a save's look lines gave that the workbook did not have, each once. */
export function bracketsSaid(before: WorkbookModel, written: readonly SheetEdit[]): string[] {
  const had = new Set(before.styles.classes.map((c) => c.numberFormat.code));
  const found = new Map<string, string>();
  for (const e of written) {
    const code = e.kind === "look" ? e.target.numberFormat : undefined;
    if (typeof code !== "string" || had.has(code) || found.has(code)) continue;
    const line = bracketsInLine(code);
    if (line !== null) found.set(code, line);
  }
  return [...found].map(
    ([code, line]) =>
      `\`number ${code}\` ends a loss with a bracket and a gain with none, so their digits stand out of line: write \`number ${line}\` in its place in format.md`,
  );
}
