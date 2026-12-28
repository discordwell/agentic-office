// The states of a Word file's tables that saves left in the colour of another state (folder/docx/diff/states.ts), as
// faults of the file: each stands until its row says another state or has a colour of its own. What a table's colours
// say cannot be read again from the saved file, where the two words share one, so the record keeps what was said.
import type { FolderNote } from "@agentic-office/contracts/folder";
import type { StillFault } from "@agentic-office/service/ao/found";

const KIND = "state";

/** Whether a row that starts with `row` has a cell that holds `words` in the colour `look`. */
const standsIn = (lines: readonly string[], row: string, look: string, words: string): boolean =>
  lines.some((l) => l.includes(row) && l.split(" | ").some((c) => c.includes(look) && c.includes(words)));

/** The faults of this kind in the file as it is: this save's, and of those `stood` lists the ones it left. */
export function statesLeft(
  notes: readonly FolderNote[],
  stood: readonly StillFault[],
  now: ReadonlyMap<string, string>,
): StillFault[] {
  const fresh = notes.flatMap((n): StillFault[] => {
    if (n.note !== "state_look" || n.left === undefined) return [];
    const { row, words, look, seen, fix } = n.left;
    const watch = { kind: KIND, sheet: "", cells: [row, look], found: words };
    const at = `"${words}" in the row of "${row}"`;
    return [{ key: `${KIND} ${row} ${words}`, at, seen, fix, rank: 2, named: true, watch }];
  });
  const lines = [...now.values()].flatMap((text) => text.split("\n").filter((l) => l.includes(" | ")));
  const faults = [...fresh, ...stood.filter((f) => f.watch?.kind === KIND)].filter(
    ({ watch: w }) => w !== undefined && standsIn(lines, w.cells[0] ?? "", w.cells[1] ?? "", w.found),
  );
  return [...new Map(faults.map((f) => [f.key, f])).values()];
}
