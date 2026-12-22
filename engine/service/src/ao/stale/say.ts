// What a save left untrue, in words: where the old value or the total stands with the words there, what a reader sees
// and what to write. A receipt says each once; the record of a file's faults keeps them while they stand.
import { plural } from "@agentic-office/contracts/view";
import type { Place } from "./places.ts";
import { standingIn, type Left, type Standing } from "./standing.ts";
import { unsummedIn, type Unsummed } from "./sums.ts";

export interface Untrue {
  /** Stays while the fault does. */
  readonly key: string;
  /** Its places with the words there. */
  readonly at: string;
  /** What a reader sees there. */
  readonly seen: string;
  /** What puts it right, a sentence without its stop. */
  readonly fix: string;
  /** The worst first: 1 where the page reads wrong, 3 where only a property or a picture's alt text does. */
  readonly rank: 1 | 3;
  /** All three as the receipt says them. */
  readonly line: string;
}

/** Lines a receipt says; the rest are counted. */
const SAID = 3;
/** Places one line names. */
const PLACES = 3;
/** The words kept on each side of a value quoted from a long text. */
const ROOM = 28;

/** The words round a value in its place: whole when short, else cut at a word on each side; a row less its empty cells. */
export function snippet(text: string, at: number, length: number): string {
  const line = text.replace(/\s/gu, " ");
  const whole = line.length <= ROOM * 2 + length;
  const from = whole || at <= ROOM ? 0 : Math.min(line.indexOf(" ", at - ROOM) + 1, at);
  const end = at + length + ROOM;
  const to = whole || end >= line.length ? line.length : Math.max(line.lastIndexOf(" ", end), at + length);
  const cut = line.slice(from, to).replace(/\s*(?:\|\s*)+/gu, " | ").replace(/^ \| | \| $/gu, "");
  return `${from > 0 ? "…" : ""}${cut.trim()}${to < line.length ? "…" : ""}`;
}

const where = (l: Pick<Left, "place" | "at" | "text">): string =>
  `${l.place.at} ("${snippet(l.place.text, l.at, l.text.length)}")`;
const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/** What to do about places no line of the folder writes. */
const LINELESS = "change it in the saved file's XML, or say in your reply that it stays";

function standingUntrue(s: Standing): Untrue {
  const lines = s.left.filter((l) => l.place.lineless !== true);
  const all = [...lines, ...s.left.filter((l) => l.place.lineless === true)];
  const more = all.length - PLACES;
  const at = listed([
    ...all.slice(0, PLACES).map(where),
    ...(more > 0 ? [`${plural(more, "more place")}, which ao find names`] : []),
  ]);
  const [one, ...others] = s.changed;
  const changed = others.length === 0 ? (one?.at ?? "") : `${s.changed.length} places`;
  const forms = listed([...new Set(lines.map((l) => `"${l.now}"`))]);
  // A table's figure that a sentence no longer quotes is as likely the right one.
  const quoted = s.kind === "figure" && lines.every((l) => l.place.kind === "row") && s.changed.every((p) => p.kind !== "row");
  const write = quoted
    ? `make the two agree: ${forms} there, or "${s.was}" again in ${s.changed.length === 1 ? "the other" : "the others"}`
    : `write ${forms} there, unless it means another ${s.kind}`;
  const none = `${lines.length === 0 ? "no line of the folder holds it" : "what no line of the folder holds"}: ${LINELESS}`;
  const fix = [...(lines.length === 0 ? [] : [write]), ...(lines.length === all.length ? [] : [none])].join("; ");
  return {
    key: `standing ${s.was} ${all.map((l) => l.place.id).join(" ")}`,
    at,
    seen: `${all.length === 1 ? "it still says" : "they still say"} "${s.was}", where ${changed} now ${others.length === 0 ? "says" : "say"} "${s.now}"`,
    fix: capital(fix),
    rank: s.left.every((l) => l.place.kind === "unseen") ? 3 : 1,
    line: `"${s.was}", changed to "${s.now}" in ${changed}, still stands in ${at}. ${capital(fix)}.`,
  };
}

const capital = (s: string): string => s.slice(0, 1).toUpperCase() + s.slice(1);

function sumUntrue({ place, shows, adds, rows: [first, last] }: Unsummed): Untrue {
  const at = where({ place, at: place.text.lastIndexOf(shows), text: shows });
  const was = `was the sum of the rows from ${first.at} to ${last.at} and no longer is: they add up to ${adds}`;
  const fix = `Write "${adds}" there, or put right the row that is wrong`;
  const line = `"${shows}" in ${at} ${was}. ${fix}.`;
  return { key: `sum ${place.id} ${shows}`, at, seen: `"${shows}" ${was}`, fix, rank: 1, line };
}

/** What the changes from `before` to `after`, the file's places then and now, left untrue in it. */
export function untrueIn(
  before: readonly Place[],
  after: readonly Place[],
  unseen: () => readonly Place[],
): Untrue[] {
  return [...unsummedIn(before, after).map(sumUntrue), ...standingIn(before, after, unseen).map(standingUntrue)];
}

/** The receipt's lines: the first of them, and how many more there are. */
export function untrueLines(all: readonly Untrue[]): string[] {
  const more = all.length - SAID;
  const rest = `${plural(more, "more thing")} this save left untrue: put these right and save, and the next receipt names ${more === 1 ? "it" : "them"}.`;
  return [...all.slice(0, SAID).map((u) => u.line), ...(more > 0 ? [rest] : [])];
}
