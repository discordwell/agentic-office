// What Word will draw wrong that a save made (core/drawn, the turn card's `drawn`), each at the folder line of its
// block: one line for each fault, the lines it is on named together. A fault the file had before the save, in words
// the save rewrote, goes under its own head: the save did not make it. So do words that fit by a hair, said of the save
// that made them do so and of no later one.
import { lineRuns, linesSaid, type LineAt } from "@agentic-office/contracts/folder";
import type { LineOfAnchor } from "./receipt.ts";

/** At most this many faults are listed under a head; the rest are counted. */
const SHOWN = 12;

type Fault = { readonly anchor: string; readonly text: string; readonly before?: true; readonly hair?: true };

function listed(head: string, faults: readonly Fault[], lineOf: LineOfAnchor): string[] {
  if (faults.length === 0) return [];
  const byText = new Map<string, { at: LineAt[]; loose: string[] }>();
  for (const d of faults) {
    const g = byText.get(d.text) ?? { at: [], loose: [] };
    const at = lineOf(d.anchor);
    if (at === null) g.loose.push(`{${d.anchor}}`);
    else g.at.push(at);
    byText.set(d.text, g);
  }
  const said = [...byText].map(([text, g]) => {
    const files = [...new Set(g.at.map((a) => a.file))].map((file) => {
      const lines = g.at.filter((a) => a.file === file).map((a) => a.line);
      return `${file} ${linesSaid(lineRuns(lines), (runs) => runs.join(", "))}`;
    });
    return `- ${[...files, ...g.loose].join(", ")}: ${text}.`;
  });
  return [
    head,
    ...said.slice(0, SHOWN),
    ...(said.length > SHOWN ? [`- and ${said.length - SHOWN} more`] : []),
  ];
}

export function drawnLines(drawn: readonly Fault[] | undefined, lineOf: LineOfAnchor): string[] {
  const all = drawn ?? [];
  return [
    ...listed(
      "Word will draw these wrong, made by this save:",
      all.filter((d) => d.before !== true && d.hair !== true),
      lineOf,
    ),
    ...listed(
      "Word will still draw these wrong, as it did before this save:",
      all.filter((d) => d.before === true),
      lineOf,
    ),
    ...listed(
      "Whole as measured here, by a hair, since this save (Word breaks and spaces lines a little otherwise):",
      all.filter((d) => d.hair === true),
      lineOf,
    ),
  ];
}
