// How often the agent's lines hold each ⟦…⟧ token of the base's.
import type { InlineToken } from "@agentic-office/contracts";
import type { FolderLine } from "@agentic-office/contracts/folder";
import { keptWith } from "../../../core/kept.ts";
import type { BaseView } from "./base.ts";

/** The atoms of the base's lines, as the agent's lines hold them. */
export interface HeldAtoms {
  /** As often as the base's, or more: one gone from its place went to another. */
  readonly elsewhere: ReadonlySet<string>;
  /** No more often than the base's: one in a new place is no new one. */
  readonly moved: ReadonlySet<string>;
}

type Counts = ReadonlyMap<string, number>;
function countsIn(lines: readonly FolderLine[]): Counts {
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
}
/** By a file's lines as the base has them. */
const countsBy = keptWith<Counts>();

export function heldAtoms(view: BaseView, now: ReadonlyMap<string, readonly FolderLine[]>): HeldAtoms {
  const all = new Set<string>();
  // How many more of each the agent's lines hold than the base's: a file nobody wrote in holds as many.
  const more = new Map<string, number>();
  for (const [path, { lines }] of view.own) {
    const had = countsBy(lines, [], () => countsIn(lines));
    for (const a of had.keys()) all.add(a);
    const has = now.get(path);
    if (has === lines) continue;
    for (const [a, n] of had) more.set(a, (more.get(a) ?? 0) - n);
    for (const [a, n] of countsIn(has ?? [])) more.set(a, (more.get(a) ?? 0) + n);
  }
  const those = (is: (n: number) => boolean): Set<string> => new Set([...all].filter((a) => is(more.get(a) ?? 0)));
  return { elsewhere: those((n) => n >= 0), moved: those((n) => n <= 0) };
}
