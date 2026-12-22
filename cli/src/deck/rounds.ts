// The calls a save sends a tool's changes in: as few as hold no two ops on one unit, which a call refuses.
import type { Change } from "./change.ts";

/** A change of a table's rows, columns or one cell's colours: a call edits one grid by them all, in their order. */
const isGridOp = (c: Change): boolean =>
  c.tool === "deck.table" && !("table" in c.op) && !("add" in c.op);

/**
 * Changes in rounds where no two name the same target, since a call refuses two ops on one unit; a change goes after
 * the last round that names one of its units, so a line moved after another that moves goes once that one has. A
 * table's rows, columns and cells' colours all go in one, so a new row may take the look of a row the save deletes.
 */
export function rounds(changes: readonly Change[]): Change[][] {
  const out: { changes: Change[]; targets: Set<string> }[] = [];
  for (const c of changes) {
    // Every unit an op names counts: a bullet moved after another and that other's level are two ops on it. A group's
    // member takes its place on the slide once its group has its own.
    const names = isGridOp(c) ? [] : c.anchors.filter((a) => a !== "");
    const last = out.findLastIndex((x) => [...names, ...(c.within ?? [])].some((a) => x.targets.has(a)));
    let r = out[last + 1];
    if (r === undefined) {
      r = { changes: [], targets: new Set() };
      out.push(r);
    }
    r.changes.push(c);
    for (const a of names) r.targets.add(a);
  }
  return out.map((r) => r.changes);
}
