// The fields and links of a Word file that saves left pointing at nothing (service/ao pointless.ts), as faults of the
// file: each stands while its line holds the field or link. The save that took out what it points at names it; no later save finds it
// new, so the record keeps it with its line's anchor. A break before an empty page is left to what is said of pages.
import { leftPointingIn, pointless } from "@agentic-office/service/ao";
import type { FolderNote, LineAt } from "@agentic-office/contracts/folder";
import type { StillFault } from "@agentic-office/service/ao/found";

const KIND = "pointing";

/** What the line of such a fault holds while it stands. */
const FIELDS = { contents: "⟦field TOC", REF: "⟦field REF", PAGEREF: "⟦field PAGEREF", NOTEREF: "⟦field NOTEREF" } as const;

const upper = (t: string): string => `${t.slice(0, 1).toUpperCase()}${t.slice(1)}`;

/** This save's, from its report's `notes`, and those `stood` lists that it left; `now`: the folder's files. */
export function pointlessLeft(
  notes: readonly FolderNote[],
  stood: readonly StillFault[],
  now: ReadonlyMap<string, string>,
  lineOf: (anchor: string) => LineAt | null,
): StillFault[] {
  const fresh = leftPointingIn(notes).flatMap((n): StillFault[] => {
    if (n.what === "section" || n.what === "page") return [];
    const { seen, fix } = pointless(n, "a save");
    const watch = { kind: KIND, sheet: "", cells: [n.anchor], found: n.what === "link" ? `](${n.to?.[0] ?? "#"}` : FIELDS[n.what] };
    const line = `: ${pointless(n, "this save").seen}: `;
    return [{ key: `${KIND} ${n.what} ${n.anchor}`, at: "", seen, fix: upper(fix), rank: 1, named: true, line, watch }];
  });
  const all = new Map([...stood.filter((f) => f.watch?.kind === KIND), ...fresh].map((f) => [f.key, f]));
  return [...all.values()].flatMap((f) => {
    const at = lineOf(f.watch?.cells[0] ?? "");
    const line = at === null ? "" : (now.get(at.file)?.split("\n")[at.line - 1] ?? "");
    return at === null || !line.includes(f.watch?.found ?? "") ? [] : [{ ...f, at: `${at.file} line ${at.line}` }];
  });
}
