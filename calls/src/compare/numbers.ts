// The numbers of a list's items. One that is another now because an item before it came, went or moved is told in a
// note, as `change` tells it; one that is another with nothing of that kind before it was given another start, which is
// a change of its line.
import type { Laid, Layout } from "../layout.ts";
import type { SaidChange } from "../changes.ts";
import type { Note } from "../types.ts";
import type { Pairs } from "./compare.ts";
import type { Unit } from "./units.ts";

/** At most this many new numbers are named, and the rest counted. */
const NAMED = 5;

const listOf = (u: Unit | undefined): { readonly listId: number; readonly label: string } | null => {
  const body = u?.kind === "text" ? u.blocks[0]?.body : undefined;
  return body?.k !== "text" || body.list === null || (body.list.label ?? "") === "" ? null : { listId: body.list.listId, label: body.list.label ?? "" };
};

export interface Numbers {
  /** By line of the newer file: what its number was and is, where nothing before it says why. */
  readonly turned: ReadonlyMap<Laid, string>;
  readonly note: Note | null;
}

export function numbersBetween(before: Layout, after: Layout, { was, nowOf, moved, units }: Pairs, changes: readonly SaidChange[]): Numbers {
  const turned = new Map<Laid, string>();
  const followed: { readonly line: Laid; readonly was: string; readonly now: string }[] = [];
  const relisted = new Set(changes.filter((c) => /(?:^| · )(?:numbers|list level) /u.test(c.what ?? "")).map((c) => c.line));
  // Where an item went, by the line of the newer file that comes after it.
  const left = new Set<Laid>();
  let gone = false;
  for (const l of before.lines) {
    const now = nowOf.get(l);
    if (now === undefined) gone ||= listOf(units.get(l)) !== null;
    else if (gone) {
      left.add(now);
      gone = false;
    }
  }
  let why = false;
  const restarted = new Set<number>();
  for (const l of after.lines) {
    const now = listOf(units.get(l));
    if (left.has(l)) why = true;
    const old = was.get(l);
    if (now === null) continue;
    if (old === undefined || moved.has(l) || relisted.has(l.line)) {
      why = true;
      continue;
    }
    const then = listOf(units.get(old));
    if (then === null || then.label === now.label) continue;
    if (why || restarted.has(now.listId)) followed.push({ line: l, was: then.label, now: now.label });
    else {
      restarted.add(now.listId);
      turned.set(l, `number ${then.label} → ${now.label}`);
    }
  }
  const [first] = followed;
  if (first === undefined) return { turned, note: null };
  const said = followed.slice(0, NAMED).map((x) => `${x.was} is now ${x.now}`).join(", ");
  const more = followed.length > NAMED ? `, and ${String(followed.length - NAMED)} more` : "";
  return { turned, note: { code: "renumbered", line: first.line.line, said: `Its number and those after it in its list changed: ${said}${more}`.replace(/\.?$/u, ".") } };
}
