// Where a new or copied slide goes as a save adds it. A save moves the standing slides, then makes the copies, then
// the new slides (send.ts), so each goes after the slide nearest above it in the folder that is there by then: a
// standing one, or a copy or new slide an earlier call made, whose anchor only its making gives. Those that go after
// one slide in one call are put in the folder's order by the engine, so none needs a word of the one before it.
import { sentAs, type Change } from "./change.ts";
import type { Now } from "./slides-now.ts";

export interface StandsAfter {
  /** The nearest standing slide above it, or "start". */
  readonly after: string;
  /** The files of the copies and new slides between that slide and it, the nearest first. */
  readonly above: readonly string[];
}

export function standsAfter(now: readonly Now[], i: number): StandsAfter {
  const at = now.slice(0, i).findLastIndex((x) => x.slide !== null);
  return {
    after: now[at]?.slide?.anchor ?? "start",
    above: now
      .slice(at + 1, i)
      .map((x) => x.file)
      .reverse(),
  };
}

/** The add or copy with the slide it goes after, now that those `made` holds are there. */
export function placedAfter(c: Change, made: ReadonlyMap<string, string>): Change {
  if (c.stands === undefined) return c;
  const near = c.stands.above.find((file) => made.has(file));
  const after = (near === undefined ? undefined : made.get(near)) ?? c.stands.after;
  // A copy goes right after its original where nothing stands above it.
  return after === "start" && "duplicate" in c.op ? c : sentAs(c, { op: { ...c.op, after } });
}

/** Copies in the calls they go in: with no standing slide above it, one that goes after another waits for that one. */
export function inTurn(copies: readonly Change[]): Change[][] {
  const out: Change[][] = [];
  for (const c of copies) {
    const last = out.at(-1);
    const waits =
      c.stands?.after === "start" && last?.some((x) => c.stands?.above.includes(x.at.file)) === true;
    if (last === undefined || waits) out.push([c]);
    else last.push(c);
  }
  return out;
}
