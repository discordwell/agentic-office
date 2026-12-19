// Which departures' ⚑ lines offer to put their piece back. Deleting one puts the piece to its class's look and place,
// which is the agent's to ask only where a save made the departure: on a piece the save added or changed (an anchor
// its lines name), and at every later save while the line stands. At ao open, and on a piece no save changed (a
// class that moved under it as other pieces changed), a departure is its author's: it is shown with no offer, and its
// line deleted asks for nothing. Nor is one offered on a piece that departed from its class before the save: its
// class's look is not the one it had, so "back" would give it a look it never had (white words on a dark tile made
// dark).
import type { PieceView } from "@agentic-office/contracts";
import { flagText } from "@agentic-office/contracts/deck-view";
import { PUT_BACK } from "@agentic-office/service/ao/deck";
import type { Before } from "./lone-words.ts";

const NONE: ReadonlySet<string> = new Set();

/** The anchors a change on the piece names: its own, its units' and its paragraphs'. */
const anchorsOf = (v: PieceView): string[] => [
  v.anchor,
  ...v.units.flatMap((u) => [
    ...(u.anchor === null ? [] : [u.anchor]),
    ...u.paragraphs.flatMap((x) => (x.anchor === null ? [] : [x.anchor])),
  ]),
];

/** The words of the piece's departures' ⚑ lines, its paragraphs' among them. */
const departures = (v: PieceView): string[] =>
  [...v.flags, ...v.units.flatMap((u) => u.paragraphs.flatMap((x) => x.flags))].flatMap((f) =>
    f.flag === "departs" ? [flagText(f, new Map(), [])] : [],
  );

/** A departure's ⚑ line as the folder writes it (departureText): a look or place unlike its class's, an off-theme one. */
const DEPARTED =
  /^⚑ .*(?:; class .+ is |, not a theme (?:colour|font)|its place \(|; its class is drawn at |typed in a text box)/u;

/** Whether a save made piece `v` or changed it: it is new since the folder before (`was`), or its changes name it. */
export const changedBy = (v: PieceView, was: Before | null): boolean =>
  was !== null && (!was.lines.has(v.anchor) || anchorsOf(v).some((a) => was.changed.has(a)));

/** The departures of piece `v` whose ⚑ lines offer to put it back, from its lines before the save (`was`). */
export function backsOf(v: PieceView, was: Before | null): ReadonlySet<string> {
  if (was === null) return NONE;
  const before = was.lines.get(v.anchor) ?? [];
  const made = changedBy(v, was) && !before.some((l) => DEPARTED.test(l));
  return new Set(
    departures(v).filter(
      (words) => before.includes(`${words} ${PUT_BACK}`) || (made && !before.includes(words)),
    ),
  );
}
