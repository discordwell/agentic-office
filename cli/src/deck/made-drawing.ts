// A new drawing as its add made it, where its line did not ask it so: smaller than typed, for all of it to stay inside
// its box, with the box that holds it as typed. The receipt's line of the add says it, and where its group and its
// pieces now stand, so that one line tells a drawing.
import { SCALED } from "@agentic-office/service/core/deck-write";
import type { Change } from "./change.ts";
import type { PlacedPiece } from "./placed.ts";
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

/** The written changes, each new drawing's add with its group's anchor, box and lines; and the other pieces placed. */
export function drawingsPlaced(sent: Sent, placed: readonly PlacedPiece[]): { readonly sent: Sent; readonly others: readonly PlacedPiece[] } {
  const told = new Set<PlacedPiece>();
  const said = (c: Change): Change => {
    const made = c.makes === undefined || c.tool !== "deck.shapes" || !("svg" in c.op) ? undefined : sent.pieces.get(c.makes);
    const group = made === undefined ? undefined : placed.find((p) => p.anchor === made.anchor);
    if (group === undefined) return c;
    told.add(group);
    const box = group.shown.slice(Math.max(0, group.shown.indexOf(" · x ")));
    return { ...c, at: { ...c.at, file: group.file, line: group.line }, what: `${c.what}, now {${group.anchor}}${box}${group.pieces}` };
  };
  const written = sent.written.map(said);
  return { sent: { ...sent, written }, others: placed.filter((p) => !told.has(p)) };
}
