// How often the agent's lines hold each ⟦…⟧ token of the base's.
import type { InlineToken } from "@agentic-office/contracts";
import type { FolderLine } from "@agentic-office/contracts/folder";
import type { BaseView } from "./base.ts";

/** The atoms of the base's lines, as the agent's lines hold them. */
export interface HeldAtoms {
  /** As often as the base's, or more: one gone from its place went to another. */
  readonly elsewhere: ReadonlySet<string>;
  /** No more often than the base's: one in a new place is no new one. */
  readonly moved: ReadonlySet<string>;
}

export function heldAtoms(view: BaseView, now: ReadonlyMap<string, readonly FolderLine[]>): HeldAtoms {
  const count = (lines: readonly FolderLine[]): Map<string, number> => {
    const n = new Map<string, number>();
    const add = (tokens: readonly InlineToken[]): void => {
      for (const t of tokens)
        if (t.t === "atom") n.set(t.token, (n.get(t.token) ?? 0) + 1);
        else if (t.t === "link") add(t.children);
    };
    for (const l of lines)
      if (l.kind === "block") add(l.text);
      else if (l.kind === "row") l.cells.flat().forEach(add);
    return n;
  };
  const files = [...view.files.values()].flat().map((f) => f.path);
  const base = count([...view.entries.values()].map((e) => e.line));
  const agent = count(files.flatMap((f) => now.get(f) ?? []));
  const those = (is: (now: number, was: number) => boolean): Set<string> =>
    new Set([...base].flatMap(([a, k]) => (is(agent.get(a) ?? 0, k) ? [a] : [])));
  return { elsewhere: those((n, k) => n >= k), moved: those((n, k) => n <= k) };
}
