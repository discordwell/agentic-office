// The answers a PDF's fields cut off at the end, and what each one's box has room for: several lines of the same
// letters where it is high enough, which reads better than one line in tiny ones; smaller letters where it is not.
// Then those whose box has no room for all their lines, and those whose stored look leaves a part of them out.
import { cut, cutAnswers, fieldName, some, type CutAnswer, type Finding } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";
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
const LOOK = "the field does so already, but not the look the file stores of it, /AP: draw that anew";

function mended(cuts: readonly Put[]): string {
  const of = (room: Room): string[] => {
    const names = [...new Set(cuts.filter((c) => roomOf(c) === room).map(nameOf))];
    if (names.length === 0) return [];
    return [`${cuts.length === 1 ? "it" : some(names)} ${MENDS[room][names.length === 1 ? 0 : 1]}`];
  };
  const high = cuts.filter((c) => roomOf(c) !== "one line");
  const flag = high.some((c) => c.field?.flags.multiline !== true) ? ` (${MULTILINE})` : high.length > 0 ? ` (${LOOK})` : "";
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

/** The last words that show, as the place where an answer stops. */
const stops = (shows: string): string => (shows.length <= 24 ? `"${shows}"` : `"…${shows.slice(-23).replace(/^\S*\s/u, "")}"`);
const boxed = (c: CutAnswer): string => quoted(fieldName(c.field));

function part(cuts: readonly CutAnswer[]): Finding[] {
  const [first] = cuts;
  if (first === undefined) return [];
  const comb = cuts.some((c) => c.field.flags.comb) ? ", one letter to a cell where the field has cells" : "";
  return [
    {
      key: `answers in part ${cuts.map((c) => `${c.field.fullName} ${c.answer}`).join("|")}`,
      at: "the form",
      seen: `${cuts.length === 1 ? "" : `${cuts.length} answers show in part (${some([...new Set(cuts.map(boxed))])}): `}the look (/AP) of ${boxed(first)} shows ${quoted(first.shows)}, where its answer is ${quoted(first.answer)}`,
      fix: `Draw ${cuts.length === 1 ? "its look" : "their looks"} anew from the whole answer${comb}`,
      rank: 1,
    },
  ];
}

/** The answers whose letters their look draws at one spot, as a script does that knows no cells. */
function piled(cuts: readonly CutAnswer[]): Finding[] {
  const [first] = cuts;
  if (first === undefined) return [];
  const names = some([...new Set(cuts.map(boxed))]);
  return [
    {
      key: `answers piled ${cuts.map((c) => `${c.field.fullName} ${c.answer}`).join("|")}`,
      at: "the form",
      seen: `the ${cuts.length === 1 ? "look" : "looks"} (/AP) of ${names} ${cuts.length === 1 ? "draws" : "draw"} the letters of the answer one on another`,
      fix: `Draw ${cuts.length === 1 ? "it" : "them"} anew${cuts.some((c) => c.field.flags.comb) ? ", one letter to a cell" : ""}`,
      rank: 1,
    },
  ];
}

/** The answers whose box has no room for all their lines; `by`: the one program that cuts them, "" where the file's own look does. */
function lines(cuts: readonly CutAnswer[], by: "" | "Preview"): Finding[] {
  const [first] = cuts;
  if (first === undefined) return [];
  const one = cuts.length === 1;
  const names = some([...new Set(cuts.map(boxed))]);
  const sizes = cuts.flatMap((c) => (c.fits === null ? [] : [c.fits]));
  const size = sizes.length < cuts.length ? null : Math.min(...sizes);
  const whose = one ? `the box of ${boxed(first)} has no room for all of its answer` : `${cuts.length} boxes (${names}) have no room for all of their answers`;
  const room = one ? "Let the box take all the room printed for it" : "Let each box take all the room printed for it";
  return [
    {
      key: `answers in lines ${by} ${cuts.map((c) => `${c.field.fullName} ${c.answer}`).join("|")}`,
      at: "the form",
      seen: `${whose}${by === "" ? "" : ` in Preview, which sets ${one ? "it" : "them"} anew at the field's own size`}: ${one ? "it" : boxed(first)} ${first.shows === "" ? "shows none of it" : `stops at ${stops(first.shows)}`}`,
      fix: size === null ? `${room}, or carry the answer on on a page of its own and say so in the box` : `${room}, or set its letters at ${size} pt in /DA, and draw the look (/AP) anew at that size`,
      rank: by === "" ? 1 : 2,
    },
  ];
}

export function unshownParts({ was, now }: PdfLook): Finding[] {
  const id = (c: CutAnswer): string => `${c.how} ${c.field.fullName} ${c.answer}`;
  const had = new Set(was === null ? [] : cutAnswers(was).map(id));
  const cuts = cutAnswers(now).filter((c) => !had.has(id(c)));
  const of = (how: CutAnswer["how"]): CutAnswer[] => cuts.filter((c) => c.how === how);
  return [...part(of("part")), ...piled(of("piled")), ...lines(of("lines"), ""), ...lines(of("Preview"), "Preview")];
}
