// A bring of part of the copies (ao bring --only): for each of the words given, the changes and comments whose own
// words hold them; for words no change or comment holds, everything the copies did in the paragraphs and rows whose
// text holds them. A change comes with what it goes with (a move's other half, the words of its new paragraph). What
// was not asked for is not brought, and no line of the receipt speaks of it.
import { commentText } from "../projection/blocks.ts";
import type { Change } from "./changes.ts";
import type { CopyIn, UnitIn } from "./pair.ts";

export interface Asked {
  readonly changes: ReadonlySet<Change>;
  /** The copies' comments asked for, by "copy:id". */
  readonly comments: ReadonlySet<string>;
  /** The file's units a change asked for is in, or whose text holds words given. */
  readonly units: ReadonlySet<number>;
  /** Whether words hold one of those given: a row's the copies insert or delete, a comment's a copy marks done. */
  readonly holds: (text: string) => boolean;
  /** Words that name nothing in the copies. */
  readonly none: readonly string[];
}

const marksIn = (u: UnitIn): string[] =>
  u.parts.flatMap((p) =>
    p.edits.added
      .flat()
      .flatMap(({ atom: a }) =>
        a.k === "mark" && (a.kind === "start" || a.kind === "ref")
          ? [`${p.copy}:${a.id ?? ""}`]
          : [],
      ),
  );

/** What the words ask for. `groups`: the changes that are written or left out together. */
export function askedOf(
  words: readonly string[],
  units: ReadonlyMap<number, UnitIn>,
  ins: readonly CopyIn[],
  groups: readonly (readonly Change[])[],
  rowTexts: readonly string[],
): Asked {
  const all = [...units.values()];
  const changes = new Set<Change>();
  const comments = new Set<string>();
  const named = new Set<number>();
  const none: string[] = [];
  const said = ins.flatMap((c, k) =>
    [...c.comments.wdoc.comments.keys()]
      .filter((id) => !c.comments.matched.has(id))
      .map((id) => ({ key: `${k}:${id}`, text: commentText(c.comments.wdoc, id) })),
  );
  const holds = (text: string): boolean => words.some((w) => text.includes(w));
  for (const w of words) {
    const hit = all.flatMap((u) =>
      u.parts.flatMap((p) =>
        p.changes.filter((c) => c.deleted.includes(w) || c.inserted.includes(w)),
      ),
    );
    const notes = said.filter((s) => s.text.includes(w));
    if (hit.length > 0 || notes.length > 0) {
      for (const c of hit) changes.add(c);
      for (const s of notes) comments.add(s.key);
      continue;
    }
    const here = all.filter((u) => u.unit.text.includes(w));
    if (here.length === 0 && !rowTexts.some((t) => t.includes(w))) none.push(w);
    for (const u of here) {
      named.add(u.unit.index);
      for (const c of u.parts.flatMap((p) => p.changes)) changes.add(c);
      for (const m of marksIn(u)) comments.add(m);
    }
  }
  for (const g of groups) if (g.some((c) => changes.has(c))) for (const c of g) changes.add(c);
  for (const c of changes) named.add(c.unit);
  return { changes, comments, units: named, holds, none };
}
