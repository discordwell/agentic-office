// The calls a save sends a tool's changes in: as few as hold no two ops on one unit, which a call refuses, and no two
// new pieces of one slide.
import type { Change } from "./change.ts";

/** A change of a table's rows, columns or one cell's colours: a call edits one grid by them all, in their order. */
const isGridOp = (c: Change): boolean =>
  c.tool === "deck.table" && !("table" in c.op) && !("add" in c.op);

/** The units a change writes that a call takes one op of. A copy writes none of its original's, so a call takes many. */
const writes = (c: Change): readonly string[] =>
  isGridOp(c) || "duplicate" in c.op ? [] : c.anchors.filter((a) => a !== "");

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
    const names = writes(c);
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

/** A new card of a row, whose words are fitted with the row's, and a piece copied whole to a slide: a call of its own. */
const isLone = (c: Change): boolean => "row" in c.op || c.whole !== undefined;

/**
 * New pieces, inserts and restacks in rounds that hold one a slide, each slide's in their order: what a slide takes is
 * laid out beside what it holds by then, and nothing of it hangs on another slide. So a save of new pieces on every
 * slide of a deck sends as many calls as the slide with the most of them asks.
 */
export function bySlide(changes: readonly Change[]): Change[][] {
  const out: { changes: Change[]; slides: Set<string>; lone: boolean }[] = [];
  for (const c of changes) {
    const [slide, lone] = [c.slide ?? "", isLone(c)];
    const last = out.findLastIndex((r) => r.slides.has(slide));
    let r = lone ? undefined : out.slice(last + 1).find((x) => !x.lone);
    if (r === undefined) {
      r = { changes: [], slides: new Set(), lone };
      out.push(r);
    }
    r.changes.push(c);
    r.slides.add(slide);
  }
  return out.map((r) => r.changes);
}
