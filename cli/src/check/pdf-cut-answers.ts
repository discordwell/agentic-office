// The answers a PDF's fields cut off at the end, and what each one's box has room for: several lines of the same
// letters where it is high enough, which reads better than one line in tiny ones; smaller letters where it is not; and
// more room, or a page of its own, where the letters would be too small to read.
// Then those whose box has no room for all their lines, those whose stored look leaves a part of them out, and those
// with more characters than their field has cells.
import { CELLS_BY, cut, cutAnswers, fieldName, LEAST_READ, overCells, some, type CutAnswer, type Finding, type OverCells } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";
import type { Put } from "./pdf-notes.ts";

const quoted = (t: string): string => `"${cut(t, 32)}"`;
const nameOf = ({ field }: Put): string => quoted(field === null ? "" : fieldName(field));

/** A line's share of its letters' size, and what a box keeps clear of its edges, in points. */
const LEADING = 1.16;
export const CLEAR = 4;
/** How much longer words run where they are broken into lines, as no line is filled to its end. */
const BROKEN = 1.1;

/** Letters under this many points are read by nobody. */
const READ = LEAST_READ;

type Room = "lines" | "smaller lines" | "one line" | "a page" | "none";

/** An answer of more words than these can be carried on on a page of its own; a date or a name cannot. */
const SHORT = 3;

/** The room an answer takes: the size of its letters and how wide they run, and whether its box holds it on as many lines as it is high enough for. */
function takes({ box, runs }: Put): { readonly size: number; readonly wide: number; readonly lines: (at: number) => number; readonly hold: (at: number) => boolean } {
  const size = Math.max(...runs.map((r) => r.size));
  const wide = runs.reduce((sum, r) => sum + r.wide, 0);
  const lines = (at: number): number => Math.floor((box.bottom - box.top - CLEAR) / (LEADING * at));
  return { size, wide, lines, hold: (at) => Math.ceil((BROKEN * wide * at) / size / (box.x1 - box.x0 - CLEAR)) <= lines(at) };
}

/** What the box of a cut answer has room for. */
function roomOf(put: Put): Room {
  const { box, words } = put;
  const { size, wide, lines, hold } = takes(put);
  if (lines(size) < 2 && size * (box.x1 - box.x0 - CLEAR) >= READ * wide) return "one line";
  if (lines(size) >= 2 && hold(READ)) return hold(size) ? "lines" : "smaller lines";
  return words.trim().split(/\s+/u).length > SHORT ? "a page" : "none";
}

const MENDS: Readonly<Record<Room, readonly [one: string, several: string]>> = {
  lines: ["run on several lines in letters of this size, as its box is high enough", "run on several lines in letters of this size, as their boxes are high enough"],
  "smaller lines": ["run on several lines, in letters small enough for them", "run on several lines, in letters small enough for them"],
  none: [`have a wider box (/Rect), as far as the room printed for it goes: in this one only letters under ${READ} points show it whole`, `have wider boxes (/Rect), as far as the room printed for them goes: in these only letters under ${READ} points show them whole`],
  "a page": [
    `have all the room printed for it, or carry it on on a page of its own and say so in the box: in this box only letters under ${READ} points show it whole`,
    `have all the room printed for them, or carry them on on a page of their own and say so in the boxes: in these boxes only letters under ${READ} points show them whole`,
  ],
  "one line": ["stand in smaller letters, as its box is one line high", "stand in smaller letters, as their boxes are one line high"],
};
const MULTILINE = "a field runs on several lines once its multiline flag is set, 4096 in /Ff";
const LOOK = "the field does so already, but not the look the file stores of it, /AP: draw that anew";

/** What most viewers draw a field of such a form by, whatever look a script gave it. */
const ASKED = "the size in /DA, by which viewers draw this form anew";

function mended(cuts: readonly Put[], anew: boolean): string {
  const of = (room: Room): string[] => {
    const names = [...new Set(cuts.filter((c) => roomOf(c) === room).map(nameOf))];
    if (names.length === 0) return [];
    return [`${cuts.length === 1 ? "it" : some(names)} ${MENDS[room][names.length === 1 ? 0 : 1]}`];
  };
  const high = cuts.filter((c) => ["lines", "smaller lines"].includes(roomOf(c)));
  const flag = high.some((c) => c.field?.flags.multiline !== true) ? ` (${MULTILINE})` : high.length > 0 ? ` (${LOOK})` : "";
  const lines = [...of("lines"), ...of("smaller lines")].join("; ");
  // An answer's look is drawn for the box it finds, and stretched to one that is widened after it.
  const first = cuts.some((c) => ["a page", "none"].includes(roomOf(c))) ? ". Set a box before its answer is written" : "";
  return `Let ${[...(lines === "" ? [] : [`${lines}${flag}`]), ...of("one line").map((t) => (anew ? `${t} (${ASKED})` : t)), ...of("a page"), ...of("none")].join("; ")}${first}`;
}

/** From how many times their width, or their height, letters are seen to be stretched. */
const STRETCHED = 1.25;
const isStretched = ({ field, stretch }: Put): boolean => field !== null && (stretch > STRETCHED || stretch < 1 / STRETCHED);

/** The answers whose look was drawn for a box of another shape, as where a script widens the box after it wrote the answer. `anew`: the form asks for its fields to be drawn anew. */
export function stretched(put: readonly Put[], anew: boolean): Finding[] {
  const all = put.filter(isStretched);
  const [first] = all;
  if (first === undefined) return [];
  const one = all.length === 1;
  const by = first.stretch > 1 ? `${first.stretch.toFixed(1)} times as wide` : `${(1 / first.stretch).toFixed(1)} times as high`;
  const where = anew ? ", in programs that show the look the file holds, as Ghostscript does" : "";
  return [
    {
      key: `answers stretched ${all.map((c) => `${c.field?.fullName ?? ""} ${c.words}`).join("|")}`,
      at: "the form",
      seen: `${one ? `the answer ${quoted(first.words)} in ${nameOf(first)} is` : `${all.length} answers (${some([...new Set(all.map(nameOf))])}) are`} drawn stretched${where}, ${one ? "its letters" : `the letters of ${quoted(first.words)}`} ${by} as they should be: ${one ? "its look (/AP) was" : "their looks (/AP) were"} drawn for ${one ? "a box" : "boxes"} of another shape`,
      fix: `Write ${one ? "the answer" : "the answers"} once more now that ${one ? "the box has its" : "the boxes have their"} size, so that ${one ? "its look is" : "their looks are"} drawn for it (pypdf: update_page_form_field_values, after the box is set)`,
      rank: anew ? 2 : 1,
    },
  ];
}

/** The share of their size that letters are wide. */
const LETTER = 0.5;

/** Whether an answer's end is cut off; `anew`: its form asks for its fields to be drawn anew, and most viewers do so at the size the field asks for, on several lines where it runs on them. */
function isCut(put: Put, anew: boolean): boolean {
  const { field, box, runs, asks } = put;
  const stored = runs.some((r) => r.past >= 1);
  const { size, wide, hold } = takes(put);
  if (!anew || field === null) return stored;
  if (field.flags.multiline) return stored && asks > 0 && !hold(asks);
  // A viewer makes the letters as small as they must be where the field asks for no size.
  return asks === 0 ? stored && READ * wide > size * (box.x1 - box.x0 - CLEAR) : (wide * asks) / size > box.x1 - box.x0 + LETTER * asks;
}

/** The answers whose end their field cuts off, in one line. `anew`: the form asks for its fields to be drawn anew. */
export function cutShort(put: readonly Put[], anew: boolean): Finding[] {
  const cuts = put.filter((c) => c.field !== null && !isStretched(c) && isCut(c, anew));
  const [first] = cuts;
  if (first === undefined) return [];
  // Of answers with no look yet, another line says that they do not show.
  const later = cuts.every((c) => c.later);
  const fields = some([...new Set(cuts.map(nameOf))]);
  const now = cuts.length === 1 ? `the end of ${quoted(first.words)} is cut off in its field ${nameOf(first)}` : `${cuts.length} answers are cut off at the end of their fields (${fields}), ${quoted(first.words)} the first`;
  const then = cuts.length === 1 ? `${quoted(first.words)} has no room in its field ${nameOf(first)} once it is drawn there` : `${cuts.length} answers have no room in their fields (${fields}) once they are drawn there, ${quoted(first.words)} the first`;
  return [
    {
      key: `answers cut ${cuts.map((c) => `${c.field?.fullName ?? ""} ${c.words}`).join("|")}`,
      at: "the form",
      seen: later ? then : now,
      fix: mended(cuts, anew),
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
  const comb = cuts.some((c) => c.field.flags.comb) ? `, one letter to a cell where the field has cells (${CELLS_BY})` : "";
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

/** The answers whose look begins left of the box, as a script draws it that sets a field of cells in the middle by the width of one cell. */
function late(cuts: readonly CutAnswer[]): Finding[] {
  const [first] = cuts;
  if (first === undefined) return [];
  const one = cuts.length === 1;
  const names = [...Map.groupBy(cuts, boxed)].map(([name, of]) => (of.length === 1 ? name : `${name} (${of.length} fields)`));
  return [
    {
      key: `answers cut at the start ${cuts.map((c) => `${c.field.fullName} ${c.answer}`).join("|")}`,
      at: "the form",
      seen: `the ${one ? "look" : "looks"} (/AP) of ${some(names)} ${one ? "begins" : "begin"} left of the box, which cuts the first letters off: ${one ? "it shows" : `that of ${boxed(first)} shows`} ${quoted(first.shows)}, where its answer is ${quoted(first.answer)}`,
      fix: `Draw ${one ? "it" : "them"} anew within the box${cuts.some((c) => c.field.flags.comb) ? `, one letter to a cell where the field has cells (${CELLS_BY})` : ""}`,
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
      fix: `Draw ${cuts.length === 1 ? "it" : "them"} anew${cuts.some((c) => c.field.flags.comb) ? `, one letter to a cell (${CELLS_BY})` : ""}`,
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

/** The answers that have more characters than their field has cells for them. */
function past(over: readonly OverCells[]): Finding[] {
  const [first] = over;
  if (first === undefined) return [];
  const one = over.length === 1;
  const name = (o: OverCells): string => quoted(fieldName(o.field));
  const has = (o: OverCells, each: string): string => `${name(o)} has ${o.cells} ${o.cells === 1 ? "cell" : "cells"}${each}, and its answer ${quoted(o.answer)} has ${[...o.answer.normalize("NFC")].length}`;
  const least = [...first.past].length;
  const bare = over.flatMap((o) => (o.bare === null ? [] : [quoted(o.bare)]));
  const long = over.filter((o) => o.bare === null);
  const shorter = long.map((o) => `${one ? "Give" : `${name(o)}: give`} one of at most ${o.cells} ${o.cells === 1 ? "character" : "characters"}`).join("; ");
  return [
    {
      key: `answers past cells ${over.map((o) => `${o.field.fullName} ${o.answer}`).join("|")}`,
      at: "the form",
      seen: one
        ? `${has(first, ", one for each character")}: the last ${least === 1 ? "" : `${least} `}(${quoted(first.past)}) ${least === 1 ? "has" : "have"} no cell`
        : `${over.length} answers have more characters than their fields have cells: ${over.map((o) => has(o, "")).join("; ")}`,
      fix: [
        ...(bare.length === 0 ? [] : [`Write ${some(bare)}, without the signs between`]),
        ...(long.length === 0 ? [] : [`${shorter}, or say in your reply that the form has no room for ${long.length === 1 ? "it" : "them"}`]),
      ].join("; "),
      rank: 1,
    },
  ];
}

/** A field of no more characters takes a name's first letters. */
const INITIALS = 2;
/** The answers longer than their field takes, which nobody could type there: "Anne" where one letter goes. */
function tooLong(over: readonly OverCells[]): Finding[] {
  if (over.length === 0) return [];
  const each = over.map((o) => `${quoted(fieldName(o.field))} takes ${o.cells} ${o.cells === 1 ? "character" : "characters"} at most, and its answer ${quoted(o.answer)} has ${[...o.answer.normalize("NFC")].length}`);
  const initial = over.some((o) => o.cells <= INITIALS) ? ", as an initial for a name" : "";
  return [
    {
      key: `answers too long ${over.map((o) => `${o.field.fullName} ${o.answer}`).join("|")}`,
      at: "the form",
      seen: each.slice(0, 3).join("; ") + (each.length > 3 ? `; and ${each.length - 3} more` : ""),
      fix: `Give ${over.length === 1 ? "one that fits" : "each one that fits"}${initial}, or say in your reply that the form has no room for it`,
      rank: 2,
    },
  ];
}

export function unshownParts({ was, now }: PdfLook): Finding[] {
  const id = (c: CutAnswer): string => `${c.how} ${c.field.fullName} ${c.answer}`;
  const had = new Set(was === null ? [] : cutAnswers(was).map(id));
  const stood = new Set((was === null ? [] : [...overCells(was), ...overCells(was, false)]).map((o) => `${o.field.fullName} ${o.answer}`));
  const isNew = (o: OverCells): boolean => !stood.has(`${o.field.fullName} ${o.answer}`);
  const over = overCells(now);
  // An answer with too many characters is cut however its look is drawn.
  const cuts = cutAnswers(now).filter((c) => !had.has(id(c)) && !over.some((o) => o.field.fullName === c.field.fullName));
  const of = (how: CutAnswer["how"]): CutAnswer[] => cuts.filter((c) => c.how === how);
  return [...past(over.filter(isNew)), ...tooLong(overCells(now, false).filter(isNew)), ...part(of("part")), ...late(of("start")), ...piled(of("piled")), ...lines(of("lines"), ""), ...lines(of("Preview"), "Preview")];
}
