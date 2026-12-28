// What the saves of a piece of work left untrue in a deck: the old date in another slide's notes, a chart beside the
// table whose figures it drew, a line of the agenda with a slide's old title, "see slide 4" where it is slide 5 now.
import { deckPlaces, untrueIn, wrongWritten, type Place } from "@agentic-office/service/ao";
import { parseSlide } from "@agentic-office/service/ao/deck";
import type { Paths } from "@agentic-office/host/state";
import { leftUntrue, savedUntrue, sumsSaid, today, type LeftUntrue } from "../left-untrue.ts";
import { NO_FAULT, NO_OVERFLOW } from "./last-lines.ts";
import { knownOf, type DeckBase } from "@agentic-office/deck/folder";
import { baseFrom } from "./on-disk.ts";

export const deckPlacesOf = (b: DeckBase): Place[] =>
  deckPlaces(
    b.slides.map((s) => ({ file: s.file, doc: parseSlide(b.files[s.file] ?? "", knownOf(b), b.layouts) })),
    b.files["deck.md"] ?? "",
  );

/** An open's line on the sums the slides print that do not work out. */
export const deckSums = (base: DeckBase): string[] => sumsSaid(deckPlacesOf(base));

/**
 * `was`: the deck as this save found it; `now`: as it left it; null where the save wrote nothing. `over`: whether it is
 * written over an old deck, whose words left in it are named by themselves (left-of-old.ts): then its sums alone.
 */
export function deckUntrue(p: Paths, was: DeckBase, now: DeckBase, env: NodeJS.ProcessEnv, over: boolean): LeftUntrue | null {
  if (was.version === now.version) return null;
  if (over) return savedUntrue(wrongWritten(deckPlacesOf(was), deckPlacesOf(now)));
  return leftUntrue(p, { version: was.version, found: () => JSON.stringify(was) }, env, (found) =>
    untrueIn({ before: deckPlacesOf(baseFrom(found)), after: deckPlacesOf(now) }, () => [], today()),
  );
}

/** Places an earlier receipt named that one line names again. */
const STILL = 3;

/** A save's last lines with what its work left untrue in words, beside which none says that no fault is left. */
export function lastLines(open: readonly string[], untrue: LeftUntrue | null): readonly string[] {
  if (untrue === null || (untrue.faults.length === 0 && untrue.lines.length === 0)) return open;
  const more = untrue.still.length - STILL;
  const named = `${untrue.still.slice(0, STILL).join("; ")}${more > 0 ? `; ${more} more` : ""}`;
  return [
    ...open.map((l) => (l === NO_FAULT ? `${NO_OVERFLOW}.` : l)),
    ...(untrue.lines.length > 0 || untrue.still.length === 0 ? untrue.lines : [`Untrue still, as an earlier receipt says: ${named}.`]),
  ];
}
