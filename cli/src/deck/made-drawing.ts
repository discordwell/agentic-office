// A new drawing as its add made it, where its line did not ask it so: smaller than typed, for all of it to stay inside
// its box, with the box that holds it as typed. The receipt's line of the add says it.
import { SCALED } from "@agentic-office/service/core/deck-write";
import type { Change } from "./change.ts";
import type { Sent } from "./send.ts";

/** The written changes, each new drawing's add saying the scale it was drawn at where that is under its own. */
export function withMadeDrawings(sent: Sent): Sent {
  const own = sent.applied.flatMap((a) => a.said);
  const said = (c: Change): Change => {
    const made = c.makes === undefined ? undefined : sent.pieces.get(c.makes);
    const line = made === undefined ? undefined : own.find((s) => s.startsWith(`drawing {${made.anchor}} `));
    const from = line?.indexOf(SCALED) ?? -1;
    return line === undefined || from < 0 ? c : { ...c, what: `${c.what}, ${line.slice(from)}` };
  };
  return { ...sent, written: sent.written.map(said) };
}
