// The lines a save did not write for one reason: past the first two, a sheet's lines refused in the same words but for
// the cells they name are one line of the receipt, which counts them, as the sheet's file keeps each as it was typed.

/** A line the save did not write, and the receipt's words of it. */
export interface NotWritten {
  readonly text: string;
  readonly file: string;
  readonly line: number | null;
  readonly why: string;
}

/** Lines of one reason named each; where there are more, the first stands for all. */
const EACH = 2;

/** Why, without the cells and the forms to write, which are each line's own. */
const reasonOf = (why: string): string =>
  why.replace(/`[^`]*`/gu, "`…`").replace(/(?<![A-Za-z])\$?[A-Z]{1,3}\$?\d+/gu, "#");

/** "7 to 24, 34 to 40": the lines' numbers, those in a row as one span. */
function spans(lines: readonly number[]): string {
  const out: [number, number][] = [];
  for (const n of lines.toSorted((a, b) => a - b)) {
    const last = out.at(-1);
    if (last !== undefined && n <= last[1] + 1) last[1] = n;
    else out.push([n, n]);
  }
  return out.map(([a, z]) => (a === z ? String(a) : `${a} to ${z}`)).join(", ");
}

/** The receipt's lines of `refused`, in their order, each reason's further lines counted after its first. */
export function refusedOnce(refused: readonly NotWritten[]): string[] {
  const alike = Map.groupBy(refused, (r) =>
    r.line === null || !r.file.startsWith("sheets/") ? r : `${r.file}\n${reasonOf(r.why)}`,
  );
  return [...alike.values()].flatMap((all) => {
    const [first, ...more] = all;
    if (first === undefined || all.length <= EACH) return all.map((r) => r.text);
    const lines = more.flatMap((r) => r.line ?? []);
    return [first.text, `- ${first.file} lines ${spans(lines)} (${lines.length}): not written for the same reason, each in its own cells.`];
  });
}
