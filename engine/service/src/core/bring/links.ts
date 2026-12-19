// Changes of one copy that go together, as a move's two halves or a new paragraph and its words: written or left out
// as one.
import type { Change } from "./changes.ts";
import type { Fate } from "./clash.ts";

/** Changes that go together, per copy: those that share a link, and so on. */
export function linkGroups(changes: readonly Change[]): Change[][] {
  const groups: Change[][] = [];
  const byLink = new Map<string, Change[]>();
  for (const c of changes) {
    const joined = [...c.links].flatMap((l) => {
      const g = byLink.get(`${c.copy}|${l}`);
      return g === undefined ? [] : [g];
    });
    const into = joined[0] ?? [];
    if (joined.length === 0) groups.push(into);
    for (const g of joined.slice(1))
      if (g !== into) {
        into.push(...g);
        groups.splice(groups.indexOf(g), 1);
        for (const x of g) for (const l of x.links) byLink.set(`${x.copy}|${l}`, into);
      }
    into.push(c);
    for (const l of c.links) byLink.set(`${c.copy}|${l}`, into);
  }
  return groups;
}

/** Each group with a change left out is left out whole; the changes so turned off. */
export function whole(groups: readonly Change[][], fates: Map<Change, Fate>): Change[] {
  const off: Change[] = [];
  for (const g of groups)
    if (g.some((c) => (fates.get(c) ?? "none") === "none"))
      for (const c of g)
        if ((fates.get(c) ?? "none") !== "none") {
          fates.set(c, "none");
          off.push(c);
        }
  return off;
}
