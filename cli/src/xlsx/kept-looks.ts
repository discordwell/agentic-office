// The agent's look and rule lines a save's new format.md keeps: a line the save did not write, or wrote only some words
// of, goes back in as written, so the next save names it again and takes it once fixed: in place of the fresh line of
// its cells that the agent's file holds no more, else at the end of its sheet's lines, as does one of two lines for the
// same cells whose other line the save wrote. The `widths` line does not, as the save may have widened a column it
// names, and nor does a line of a sheet whose rows or columns the save moved, which may name other cells now.
import { sheetAbove } from "./kept-charts.ts";

/** The cells a line is about, with its rule's kind: `A5:B5`, `validation C2:C9`. */
export const aboutOf = (line: string): string => {
  const rule = /^(?:conditional|validation) .*?(?=: )/iu.exec(line)?.[0];
  return (rule ?? /^(\S+?):?(?=\s)/u.exec(line)?.[1] ?? "").toUpperCase();
};

/**
 * format.md laid out anew (`fresh`) with the lines `keep` names (1-based) of the agent's file `now` put back. `named`
 * gives a sheet's name as the save left it, null for one whose lines are not kept.
 */
export function keptLooks(
  fresh: string,
  now: string,
  keep: ReadonlySet<number>,
  named: (sheet: string) => string | null,
): string {
  const mine = now.split("\n").map((l) => l.trim());
  const held = new Set(mine);
  const out = fresh.replace(/\n$/u, "").split("\n");
  for (const k of [...keep].toSorted((a, b) => a - b)) {
    const text = mine[k - 1] ?? "";
    const about = aboutOf(text);
    const wrote = sheetAbove(mine, k - 1);
    const sheet = wrote === null ? null : named(wrote);
    if (text.startsWith("#") || about === "" || about === "WIDTHS" || sheet === null) continue;
    const head = out.indexOf(`## ${sheet}`);
    if (head < 0) {
      out.push(`## ${sheet}`, text);
      continue;
    }
    let end = head + 1;
    while (end < out.length && !(out[end] ?? "").startsWith("## ")) end++;
    const other = mine.some((l, j) => aboutOf(l) === about && !keep.has(j + 1) && sheetAbove(mine, j) === wrote);
    const own = other
      ? -1
      : out.findIndex((l, j) => j > head && j < end && aboutOf(l) === about && !held.has(l.trim()));
    if (own >= 0) out[own] = text;
    else out.splice(end, 0, text);
  }
  return `${out.join("\n")}\n`;
}
