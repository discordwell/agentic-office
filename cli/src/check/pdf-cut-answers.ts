// The answers a PDF's fields cut off at the end, and what each one's box has room for: several lines of the same
// letters where it is high enough, which reads better than one line in tiny ones; smaller letters where it is not.
import { cut, fieldName, some, type Finding } from "@agentic-office/service/ao/check";
import type { Put } from "./pdf-notes.ts";

const quoted = (t: string): string => `"${cut(t, 32)}"`;
const nameOf = ({ field }: Put): string => quoted(field === null ? "" : fieldName(field));

/** A line's share of its letters' size, and what a box keeps clear of its edges, in points. */
const LEADING = 1.16;
const CLEAR = 4;
/** How much longer words run where they are broken into lines, as no line is filled to its end. */
const BROKEN = 1.1;

type Room = "lines" | "smaller lines" | "one line";

/** What the box of a cut answer has room for. */
function roomOf({ box, runs }: Put): Room {
  const size = Math.max(...runs.map((r) => r.size));
  const lines = Math.floor((box.bottom - box.top - CLEAR) / (LEADING * size));
  const needed = Math.ceil((BROKEN * runs.reduce((sum, r) => sum + r.wide, 0)) / (box.x1 - box.x0 - CLEAR));
  if (lines < 2) return "one line";
  return needed <= lines ? "lines" : "smaller lines";
}

const MENDS: Readonly<Record<Room, readonly [one: string, several: string]>> = {
  lines: ["run on several lines in letters of this size, as its box is high enough", "run on several lines in letters of this size, as their boxes are high enough"],
  "smaller lines": ["run on several lines, in letters small enough for them", "run on several lines, in letters small enough for them"],
  "one line": ["stand in smaller letters, as its box is one line high", "stand in smaller letters, as their boxes are one line high"],
};
const MULTILINE = "a field runs on several lines once its multiline flag is set, 4096 in /Ff";

function mended(cuts: readonly Put[]): string {
  const of = (room: Room): string[] => {
    const names = [...new Set(cuts.filter((c) => roomOf(c) === room).map(nameOf))];
    if (names.length === 0) return [];
    return [`${cuts.length === 1 ? "it" : some(names)} ${MENDS[room][names.length === 1 ? 0 : 1]}`];
  };
  const flag = cuts.some((c) => roomOf(c) !== "one line" && c.field?.flags.multiline !== true) ? ` (${MULTILINE})` : "";
  const lines = [...of("lines"), ...of("smaller lines")].join("; ");
  return `Let ${[...(lines === "" ? [] : [`${lines}${flag}`]), ...of("one line")].join("; ")}`;
}

/** The answers whose end their field cuts off, in one line. */
export function cutShort(put: readonly Put[]): Finding[] {
  const cuts = put.filter(({ field, runs }) => field !== null && runs.some((r) => r.past >= 1));
  const [first] = cuts;
  if (first === undefined) return [];
  return [
    {
      key: `answers cut ${cuts.map((c) => `${c.field?.fullName ?? ""} ${c.words}`).join("|")}`,
      at: "the form",
      seen: cuts.length === 1 ? `the end of ${quoted(first.words)} is cut off in its field ${nameOf(first)}` : `${cuts.length} answers are cut off at the end of their fields (${some([...new Set(cuts.map(nameOf))])}), ${quoted(first.words)} the first`,
      fix: mended(cuts),
      rank: 1,
    },
  ];
}
