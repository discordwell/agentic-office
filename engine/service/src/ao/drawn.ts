// What Word will draw wrong that a save made (core/drawn, the turn card's `drawn`), each at the folder line of its
// block: one line for each fault, the lines it is on named together.
import { lineRuns, linesSaid, type LineAt } from "@agentic-office/contracts/folder";
import type { LineOfAnchor } from "./receipt.ts";

/** At most this many faults are listed; the rest are counted. */
const SHOWN = 12;

export function drawnLines(
  drawn: readonly { readonly anchor: string; readonly text: string }[] | undefined,
  lineOf: LineOfAnchor,
): string[] {
  if (drawn === undefined || drawn.length === 0) return [];
  const byText = new Map<string, { at: LineAt[]; loose: string[] }>();
  for (const d of drawn) {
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
    "Word will draw these wrong, made by this save:",
    ...said.slice(0, SHOWN),
    ...(said.length > SHOWN ? [`- and ${said.length - SHOWN} more`] : []),
  ];
}
