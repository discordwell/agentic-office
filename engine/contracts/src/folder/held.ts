// A save that refused no line but was held open by the layout notes its pages show, so a fix can still be saved in
// the same turn. A partial save names the notes too.
import { keep, type Line } from "../results/text.ts";
import { plural } from "../view/lines.ts";
import { listed } from "./claim-lines.ts";
import type { Held } from "./report.ts";

/** The layout notes this save made, as pages.md prints them; none when it made none. */
export const pagesLines = (pages: readonly string[] | undefined): Line[] =>
  pages === undefined || pages.length === 0
    ? []
    : [
        keep(`pages.md, as drawn now, has ${plural(pages.length, "layout note")} this save made:`),
        ...pages.map((p) => keep(p)),
      ];

/** The held save's head, its lines after the change lines, and its END line. */
export function openParts(pages: readonly string[]): {
  readonly head: string;
  readonly mid: readonly Line[];
  readonly end: string;
} {
  return {
    head: "SAVED, TURN OPEN doc_save",
    mid: [...pagesLines(pages), keep("claim: not judged yet · no claim attempt used")],
    end: "END saved, turn open · fix what the notes name and call doc_save again with your claim; a save with no change ends the turn as it is",
  };
}

/** Line numbers as runs in order, each number once: [17, 19, 20, 21] is "17" and "19 to 21". */
export function lineRuns(lines: readonly number[]): string[] {
  const sorted = [...new Set(lines)].sort((a, b) => a - b);
  const runs: string[] = [];
  for (let k = 0; k < sorted.length;) {
    let j = k;
    while (j + 1 < sorted.length && sorted[j + 1] === (sorted[j] ?? 0) + 1) j++;
    runs.push(j === k ? String(sorted[k]) : `${sorted[k]} to ${sorted[j]}`);
    k = j + 1;
  }
  return runs;
}

/** "line 17", "lines 17 and 19 to 21". */
export const linesSaid = (
  runs: readonly string[],
  join: (r: readonly string[]) => string,
): string =>
  `${runs.length === 1 && !(runs[0] ?? "").includes(" to ") ? "line" : "lines"} ${join(runs)}`;

/** The changes a refused or partial save held back with a refused line, by their lines and deletions. */
export function heldParts(held: readonly Held[]): string {
  const runs = lineRuns(held.flatMap((h) => ("lines" in h ? h.lines.map((at) => at.line) : [])));
  const parts = [
    ...(runs.length === 0 ? [] : [linesSaid(runs, listed)]),
    ...held.flatMap((h) =>
      "deleted" in h ? [`the deletion of ${listed(h.deleted.map((a) => `{${a}}`))}`] : [],
    ),
  ];
  return parts.length <= 1
    ? (parts[0] ?? "")
    : `${parts.slice(0, -1).join(", ")}, and ${parts.at(-1) ?? ""}`;
}

export const heldText = (held: readonly Held[]): string =>
  `held back: ${plural(held.length, "change")} that would save: ${heldParts(held)}`;
