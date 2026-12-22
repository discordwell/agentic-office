// Where a new or copied slide goes as a save adds it. A save moves the standing slides, then makes the copies, then
// the new slides (send.ts), so each goes after the slide nearest above it in the folder that is there by then: a
// standing one, or a copy, whose anchor only its making gives. Those that go after one slide are put in the folder's
// order by the engine, so a new slide between two copies needs no word of the new one before it.
import { sentAs, type Change } from "./change.ts";
import type { Now } from "./slides-now.ts";

export interface StandsAfter {
  /** The nearest standing slide above it, or "start". */
  readonly after: string;
  /** The files of the copies between that slide and it, the nearest first. */
  readonly copies: readonly string[];
}

export function standsAfter(now: readonly Now[], i: number): StandsAfter {
  const at = now.slice(0, i).findLastIndex((x) => x.slide !== null);
  return {
    after: now[at]?.slide?.anchor ?? "start",
    copies: now
      .slice(at + 1, i)
      .flatMap((x) => (x.copyOf === null ? [] : [x.file]))
      .reverse(),
  };
}

/** The add or copy with the slide it goes after, now that the copies `made` holds are there. */
export function placedAfter(c: Change, made: ReadonlyMap<string, string>): Change {
  if (c.stands === undefined) return c;
  const copy = c.stands.copies.find((file) => made.has(file));
  const after = (copy === undefined ? undefined : made.get(copy)) ?? c.stands.after;
  // A copy goes right after its original where nothing stands above it.
  return after === "start" && "duplicate" in c.op ? c : sentAs(c, { op: { ...c.op, after } });
}

/** Copies in the calls they go in: one that goes after another waits for that one to be made. */
export function inTurn(copies: readonly Change[]): Change[][] {
  const out: Change[][] = [];
  for (const c of copies) {
    const last = out.at(-1);
    const waits = last?.some((x) => c.stands?.copies.includes(x.at.file)) === true;
    if (last === undefined || waits) out.push([c]);
    else last.push(c);
  }
  return out;
}
