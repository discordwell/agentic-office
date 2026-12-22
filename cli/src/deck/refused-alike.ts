// What a save did not write, told once a cause: the lines of one file refused for the same reason are one entry, which
// names each line and what it asked.
import type { At } from "./change.ts";

export interface Refused {
  readonly at: At;
  /** What the line asked, as its change says it; null where the line itself is refused. */
  readonly what: string | null;
  /** What holds in its place, of a copy's line; empty for any other. */
  readonly so: string;
  readonly why: string;
}

const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/** Lines by their numbers, four or more in a row as one span: "4, 6 and 9 to 14". */
function linesSaid(lines: readonly number[]): string {
  const runs: number[][] = [];
  for (const n of lines.toSorted((a, b) => a - b)) {
    const last = runs.at(-1);
    if (last?.at(-1) === n - 1) last.push(n);
    else runs.push([n]);
  }
  return listed(runs.flatMap((r) => (r.length < 4 ? r.map(String) : [`${r[0] ?? 0} to ${r.at(-1) ?? 0}`])));
}

const said = ({ what, so, why }: Refused): string =>
  what === null ? `not written: ${why}` : `${what}. Not written${so}: ${why}`;

/** The entries of a receipt, `where` each line's place; two refusals that say the same of one line are one. */
export function refusedAlike(all: readonly Refused[], where: (at: At) => string): string[] {
  const keyOf = (r: Refused): string => JSON.stringify([r.at.file, r.what === null, r.so, r.why]);
  const by = Map.groupBy(all, keyOf);
  return [
    ...new Set(
      all.flatMap((r) => {
        const alike = by.get(keyOf(r)) ?? [r];
        const lines = [...new Set(alike.flatMap((x) => (x.at.line === null ? [] : [x.at.line])))];
        if (lines.length < 2 || alike.some((x) => x.at.line === null)) return [`- ${where(r.at)}: ${said(r)}`];
        if (alike[0] !== r) return [];
        const what = r.what === null ? null : [...new Set(alike.map((x) => x.what ?? ""))].join("; ");
        return [`- ${r.at.file} lines ${linesSaid(lines)}: ${said({ ...r, what })}`];
      }),
    ),
  ];
}
