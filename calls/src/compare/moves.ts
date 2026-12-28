// A line that stands elsewhere is one change and not two. What tells it in the two files, taken out there and put in
// here, is made one: the line where it stands now, with the revisions of both. A table goes with its rows.
import type { Laid } from "../layout.ts";
import type { WordChange } from "../types.ts";
import type { Pairs } from "./compare.ts";

/** The pairs without what moved, for a reader of the files that looks at each place by itself. */
export function standing(p: Pairs): Pairs {
  const gone = new Set([...p.was.keys()].filter((l) => p.moved.has(movedWith(p, l))));
  if (gone.size === 0) return p;
  const was = new Map([...p.was].filter(([l]) => !gone.has(l)));
  return { ...p, was, nowOf: new Map([...p.nowOf].filter(([, l]) => !gone.has(l))) };
}

/** The table that a row is of where that moved, or the line itself. */
function movedWith({ units, moved }: Pairs, l: Laid): Laid {
  const u = units.get(l);
  if (u === undefined || u.of < 0 || moved.has(l)) return l;
  return [...moved].find((t) => t.part === l.part && units.get(t)?.at === u.of) ?? l;
}

const union = (a: readonly number[], b: readonly number[]): number[] => [...new Set([...a, ...b])].sort((x, y) => x - y);

export function toldMoves(changes: readonly WordChange[], p: Pairs, idOf: (c: Omit<WordChange, "id">) => string): WordChange[] {
  if (p.moved.size === 0) return [...changes];
  const by = (kind: "added" | "removed"): Map<string, WordChange> =>
    new Map(changes.flatMap((c) => (c.kind === kind && c.line !== null ? [[c.line, c] as const] : [])));
  const [out, into] = [by("removed"), by("added")];
  const drop = new Set<WordChange>();
  const instead = new Map<WordChange, WordChange>();
  const rows = new Map<Laid, number[]>();
  for (const [now, old] of p.was) {
    const [r, a] = [out.get(old.line), into.get(now.line)];
    if (r === undefined || a === undefined) continue;
    const revisions = union(r.revisions, a.revisions);
    const table = movedWith(p, now);
    if (table === now && !p.moved.has(now)) continue;
    drop.add(r);
    const same = p.units.get(now)?.words === p.units.get(old)?.words;
    if (table !== now) rows.set(table, union(rows.get(table) ?? [], revisions));
    if (table !== now && same) {
      drop.add(a);
      continue;
    }
    const { id: _id, after, ...rest } = a;
    const edit = a.edit ?? r.edit;
    const one = {
      ...rest,
      kind: table === now ? ("moved" as const) : ("text" as const),
      oldLine: old.line,
      oldPara: old.para,
      ...(table === now && after !== undefined ? { after } : {}),
      was: r.was,
      revisions,
      ...(edit === undefined ? {} : { edit }),
    };
    instead.set(a, { id: idOf(one), ...one });
  }
  return changes.flatMap((c) => {
    if (drop.has(c)) return [];
    const one = instead.get(c);
    if (one === undefined) return [c];
    const table = [...rows.keys()].find((t) => t.line === one.line);
    if (table === undefined || one.kind !== "moved") return [one];
    const all = { ...one, revisions: union(one.revisions, rows.get(table) ?? []) };
    return [{ ...all, id: idOf(all) }];
  });
}
