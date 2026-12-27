// The things of a file a person would miss, as each format's reader gives them (word-things.ts, book-things.ts,
// deck-things.ts, pdf-things.ts), and those of the old file that the new one has no more, whoever took them out. A thing
// changed, moved or put in another's place is not gone, and neither is one that went with all that stood round it: a
// person cut that part.
import type { Area } from "@agentic-office/types";
import { bagOf, similarity } from "../../core/compare/align.ts";
import { isGuidance } from "../stale/index.ts";

export type ThingKind =
  | "sheet"
  | "slide"
  | "page"
  | "macros"
  | "table"
  | "chart"
  | "picture"
  | "text box"
  | "line"
  | "shape"
  | "watermark"
  | "diagram"
  | "object"
  | "equation"
  | "pivot table"
  | "footnote"
  | "endnote"
  | "tracked change"
  | "comment"
  | "note"
  | "answer"
  | "sentence"
  | "speaker notes"
  | "form field"
  | "control"
  | "signature"
  | "attachment"
  | "header"
  | "footer"
  | "contents"
  | "landscape section"
  | "text columns"
  | "page border"
  | "line numbers"
  | "sparklines"
  | "check boxes"
  | "open range"
  | "connection"
  | "video"
  | "reference"
  | "page number"
  | "merge field"
  | "caption number"
  | "date field"
  | "field"
  | "bookmark"
  | "link"
  | "drop-down"
  | "input rule"
  | "colour rule"
  | "slicer"
  | "name"
  | "list table"
  | "filter"
  | "panes"
  | "print setting"
  | "protection"
  | "change tracking"
  | "widths"
  | "hiding"
  | "animation"
  | "transition"
  | "section";

/** What a kind is called, one and several, how bad its loss is, 1 for what a reader looks for, and whether one is told as several. */
interface Kind {
  readonly one: string;
  readonly many: string;
  readonly rank: 1 | 2 | 3;
  readonly several: boolean;
}
const kind = (one: string, many: string, rank: Kind["rank"], several = false): Kind => ({ one, many, rank, several });

export const KINDS: Readonly<Record<ThingKind, Kind>> = {
  sheet: kind("the sheet", "sheets", 1),
  slide: kind("the slide", "slides", 1),
  page: kind("the page", "pages", 1),
  macros: kind("the macros", "macro projects", 1, true),
  table: kind("the table", "tables", 1),
  chart: kind("the chart", "charts", 1),
  picture: kind("the picture", "pictures", 1),
  "text box": kind("the text box", "text boxes", 1),
  line: kind("the line", "lines", 1),
  shape: kind("the shape", "shapes", 1),
  watermark: kind("the watermark", "watermarks", 1),
  diagram: kind("the diagram", "diagrams", 1),
  object: kind("the embedded object", "embedded objects", 1),
  equation: kind("the equation", "equations", 1),
  "pivot table": kind("the pivot table", "pivot tables", 1),
  footnote: kind("the footnote", "footnotes", 1),
  endnote: kind("the endnote", "endnotes", 1),
  "tracked change": kind("the tracked change", "tracked changes", 1),
  comment: kind("the comment", "comments", 1),
  note: kind("the note", "notes", 1),
  answer: kind("the answer", "answers", 1),
  sentence: kind("the sentence", "sentences", 1),
  "speaker notes": kind("the speaker notes", "slides' speaker notes", 1, true),
  "form field": kind("the form field", "form fields", 1),
  control: kind("the form control", "form controls", 1),
  signature: kind("the signature", "signatures", 1),
  attachment: kind("the attached file", "attached files", 1),
  header: kind("the header", "headers", 1),
  footer: kind("the footer", "footers", 1),
  contents: kind("the contents list", "contents lists", 1),
  "landscape section": kind("the landscape section", "landscape sections", 1),
  "text columns": kind("the section in columns", "sections in columns", 2),
  "page border": kind("the border round its pages", "page borders", 1),
  "line numbers": kind("the numbers beside its lines", "line numbers", 1, true),
  sparklines: kind("the sparklines", "sets of sparklines", 1, true),
  "check boxes": kind("the check boxes", "sets of check boxes", 1, true),
  "open range": kind("the range open to typing under its protection", "ranges open to typing under its protection", 2),
  connection: kind("the connection to its data", "connections to their data", 1),
  video: kind("the video or sound", "videos or sounds", 1),
  reference: kind("the live reference", "live references", 2),
  "page number": kind("the page number", "page numbers", 2),
  "merge field": kind("the merge field", "merge fields", 1),
  "caption number": kind("the caption's own number", "captions' own numbers", 2),
  "date field": kind("the date that fills itself in", "dates that fill themselves in", 2),
  field: kind("the field", "fields", 2),
  bookmark: kind("the bookmark", "bookmarks", 2),
  link: kind("the link", "links", 2),
  "drop-down": kind("the drop-down list", "drop-down lists", 2),
  "input rule": kind("the input rule", "input rules", 2),
  "colour rule": kind("the colour rule", "colour rules", 2),
  slicer: kind("the slicer", "slicers", 2),
  name: kind("the defined name", "defined names", 2),
  "list table": kind("the table", "tables", 2),
  filter: kind("the filter buttons", "sets of filter buttons", 2, true),
  panes: kind("the frozen rows and columns", "sets of frozen rows and columns", 2, true),
  "print setting": kind("the print setting", "print settings", 2),
  protection: kind("the protection", "protections", 2),
  "change tracking": kind("the setting that records each change", "settings that record each change", 2),
  widths: kind("the column widths", "sets of column widths", 2, true),
  hiding: kind("what kept it hidden", "things hidden that show now", 2),
  animation: kind("the animations", "slides' animations", 2, true),
  transition: kind("the transition", "slides' transitions", 3),
  section: kind("the section", "sections", 3),
};

/** Where a thing stands on its home, whatever it says: its placeholder there, and its edges, in inches of a slide or cells of a sheet. */
export interface Seat {
  readonly placeholder?: string | undefined;
  readonly edges: readonly number[];
}
/** The placeholder every slide has one of. */
export const TITLE = "title";

export interface Thing {
  readonly kind: ThingKind;
  /** What it stands on, as the old file names it: `sheet "Costs"`, "slide 4", "the text". */
  readonly home: string;
  /** What makes it the same thing in both files, wherever it stands. */
  readonly same: string;
  /** Its own words, "" for none. */
  readonly words: string;
  /** Those words line by line, where they may be put together with others: a line that stands elsewhere is not gone. */
  readonly lines?: readonly string[];
  /** Of a table on a slide, the words of each row's cells. */
  readonly rows?: readonly (readonly string[])[];
  /** Where on its home, with its preposition: `at H2`, `after "The boiler …"`; "" where the home says it. */
  readonly place: string;
  readonly seat?: Seat;
  /** What stands round it, as Holding.stands knows it: where one of them is gone too, a person cut the part it stood in. */
  readonly beside: readonly string[];
  /** What it is set to, for one with words beside that: what a drop-down offers, what a name stands for. */
  readonly says?: string;
  /** Of a comment, what was answered to it, where the file keeps that apart from it. */
  readonly answers?: readonly string[];
  /** Of a comment, whether it is resolved, where the file keeps that. */
  readonly resolved?: boolean;
  /** One of several alike is enough for all: a rule split over two ranges is still there. */
  readonly any?: boolean;
  /** Of a rule on cells, the first words of each column it stands on: one that is alike on other columns is another. */
  readonly columns?: readonly string[];
  /** Of a rule on cells, those cells. */
  readonly cells?: readonly Area[];
}

export interface Holding {
  readonly things: readonly Thing[];
  /** Things that stand in for one of the old file's, and that nobody would miss themselves: a table's own filter buttons. */
  readonly also?: readonly Thing[];
  /** Whether what stood round a thing still stands on its home. */
  readonly stands: (beside: string, home: string) => boolean;
}

/** One line a person reads: where, what they see, what to write; a fault of step still-faults.ts without its history. */
export interface Finding {
  /** The same while the fault stands. */
  readonly key: string;
  readonly at: string;
  readonly seen: string;
  /** What to write; "" where the line says all, as of a thing that is gone: whoever took it out may have meant it. */
  readonly fix: string;
  /** 0 for what keeps the file from opening as it should, which is said before all else. */
  readonly rank: 0 | 1 | 2 | 3;
  /** The figures of a total that does not work out: no fault where all of them were given so. */
  readonly figures?: readonly string[];
  /** What a total says, and what its rows come to. */
  readonly apart?: readonly [says: string, comes: string] | undefined;
  /** The numbers it says are typed where a formula belongs: no fault where the request gave all of them. */
  readonly typed?: readonly number[];
  /** The paper that a file has now, where another paper is all it tells: no fault where the request named it. */
  readonly paper?: string;
  /** The parts of a look that turned as a whole, where it tells nothing else: no fault where the request asked for each. */
  readonly turned?: readonly string[];
  /** The texts of each row in which it says that a cell is empty. */
  readonly rows?: readonly (readonly string[])[];
  /** The answers of a form that it says are gone. */
  readonly emptied?: readonly Emptied[];
  /** The places where it says that something is no more, by placeOf in lines.ts. */
  readonly places?: readonly string[];
  /** The things that it says are gone. */
  readonly gone?: readonly Thing[];
}

/** An answer that a form held and holds no more: the field's own name in the file, what a person calls it, and its place by placeOf in lines.ts. */
export interface Emptied {
  readonly field: string;
  readonly name: string;
  readonly held: string;
  readonly place: string;
}

/**
 * Kinds of ../stale a check of the file alone leaves out: an old name, day or amount that still stands, a product that
 * no longer works out, a stamp or a record of versions behind the change. Whether one is wrong is in what was asked for,
 * which no file says: a baseline keeps its old date, a contract its "Borrower". A long figure that the old file had in
 * both places was one figure (`agree`).
 */
const ASKED = /^(?:standing|made|behind) /u;

/** Things a change left untrue elsewhere, as findings; each under the key a save gives it, so it is said once. */
export const untrueFindings = (all: readonly (Omit<Finding, "rank"> & { readonly rank: number; readonly agree?: string })[]): Finding[] =>
  all.filter((u) => !ASKED.test(u.key) || u.agree !== undefined).map((u) => ({ key: `untrue ${u.key}`, at: u.at, seen: u.seen, fix: u.agree ?? u.fix, rank: u.rank <= 1 ? 1 : u.rank === 2 ? 2 : 3, ...(u.figures === undefined ? {} : { figures: u.figures }), ...(u.apart === undefined ? {} : { apart: u.apart }) }));

/** How like two things' words are for one to be the other changed. */
const LIKE = 0.5;
/** Things of a kind named one by one; past this many they are counted. */
const NAMED = 3;
/** Homes a kind is told of one by one; past this many it is one line of all of them. */
const HOMES = 3;
const QUOTED = 48;
/** A line of words is quoted longer: it is to be typed again. */
const LINE = 120;

export const cut = (t: string, most: number = QUOTED): string => {
  const line = t.replace(/\s+/gu, " ").trim();
  return line.length <= most ? line : `${line.slice(0, most - 1).trimEnd()}…`;
};
export const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/** The first of them, and how many more there are. */
export const some = (words: readonly string[]): string => {
  const more = words.length - NAMED;
  return more > 0 ? `${words.slice(0, NAMED).join(", ")} and ${more} more` : listed(words);
};

/** Takes from `now` one thing for each of `was` that `pairs` says it is, and gives those of `was` with none. */
function unpaired(was: readonly Thing[], now: Set<Thing>, pairs: (a: Thing, b: Thing) => boolean): Thing[] {
  return was.filter((a) => {
    for (const b of now)
      if (pairs(a, b)) {
        if (a.any !== true && b.any !== true) now.delete(b);
        return false;
      }
    return true;
  });
}

/** Kinds of which a sheet has several, each for itself: one that stands as it stood is not there in place of another. */
const APART: ReadonlySet<ThingKind> = new Set(["drop-down", "input rule", "colour rule", "print setting"]);
/** Kinds that nothing but the same stands for. */
const ITSELF: ReadonlySet<ThingKind> = new Set(["print setting"]);
const isSame = (a: Thing, b: Thing): boolean =>
  a.kind === b.kind && a.same === b.same && (a.columns === undefined || b.columns === undefined || a.columns.some((c) => c === "" || b.columns?.includes(c) === true));

/** What a person looks for of each of the documents that one file was joined from: the rest, as a header, a contents list or a filter, a file has once and for itself. */
const JOINED: ReadonlySet<ThingKind> = new Set([
  ...(["sheet", "table", "chart", "picture", "text box", "shape", "diagram", "object", "equation", "pivot table", "video"] as const),
  ...(["footnote", "endnote", "tracked change", "comment", "note", "speaker notes", "form field", "control", "signature", "attachment", "link", "bookmark"] as const),
]);

/** Fewer plain shapes and lines than this, gone from one home, were moved out of the way more often than lost. */
const DRAWING = 3;
const isDrawn = (t: Thing): boolean => t.kind === "shape";

/** Whether one of two texts may well be the other worked over. */
export const alike = (a: Pick<Thing, "words">, b: Pick<Thing, "words">): boolean =>
  a.words !== "" && b.words !== "" && similarity(bagOf(a.words), bagOf(b.words)) >= LIKE;

/** A new header takes the place of a footer that went, and a footer of a header. */
const roleOf = (t: Thing): ThingKind => (t.kind === "footer" ? "header" : t.kind);

/** Edges no further apart than this are one. */
const LITTLE = 0.1;
/** Whether two things of a kind stand in one place of one home. */
const seated = (a: Thing, b: Thing): boolean => {
  if (a.seat === undefined || b.seat === undefined || a.home !== b.home || a.kind !== b.kind) return false;
  const { placeholder, edges } = b.seat;
  return (placeholder !== undefined && placeholder === a.seat.placeholder) || a.seat.edges.every((e, i) => Math.abs(e - (edges[i] ?? Infinity)) <= LITTLE);
};

/** Whether two boxes that hold a number alone, a part's "06" and its "03", begin at one point of one slide, however wide. */
const numbered = (a: Thing, b: Thing): boolean =>
  a.kind === "text box" && b.kind === "text box" && a.home === b.home && !/\p{L}/u.test(a.words + b.words) && [0, 1].every((i) => Math.abs((a.seat?.edges[i] ?? Infinity) - (b.seat?.edges[i] ?? -Infinity)) <= LITTLE);

/**
 * Whether a thing was changed into the one that stands in its place now, which no other old thing of its home was. A
 * slide's title is changed whatever it says: words it took from a box leave no title gone.
 */
const changedIn = (was: Holding, now: Holding) => (a: Thing): boolean =>
  now.things.some((b) => seated(a, b) && (b.seat?.placeholder === TITLE || !was.things.some((o) => o.home === b.home && o.kind === b.kind && o.same === b.same)));

/** How closely one file's things are looked for in another. */
export interface How {
  /** Whether those cut with what stood round them are gone as well. */
  readonly cutToo?: boolean;
  /** Whether a note is another only by its words, wherever and as whichever kind it stands, and not by its place. */
  readonly notesByWords?: boolean;
}
export const isNote = (t: Thing): boolean => t.kind === "note" || t.kind === "comment";
const flatWords = (t: Thing): string => t.words.replace(/\s+/gu, " ").trim();

/** The things of the old file with no like one in the new, but those cut with what stood round them. */
export function goneFrom(was: Holding, now: Holding, { cutToo = false, notesByWords = false }: How = {}): Thing[] {
  const byWords = (t: Thing): boolean => notesByWords && isNote(t) && flatWords(t) !== "";
  const roles = (t: Thing): ThingKind => (byWords(t) ? "note" : roleOf(t));
  const inPlace = (pairs: (a: Thing, b: Thing) => boolean) => (a: Thing, b: Thing): boolean => !byWords(a) && pairs(a, b);
  const kinds = Map.groupBy(was.things, roles);
  const out: Thing[] = [];
  const stays = (t: Thing): boolean => cutToo || t.beside.every((b) => now.stands(b, t.home));
  for (const [kind, things] of kinds) {
    const left = new Set([...now.things, ...(now.also ?? [])].filter((t) => roles(t) === kind));
    // Of things alike, one cut with what stood round it takes no place from one whose surroundings stand.
    // A rule that another sheet had before too, as each month's has, is no other sheet's that went.
    const own = new Map<Thing, boolean>();
    const stood = (b: Thing): boolean => own.get(b) ?? own.set(b, things.some((o) => o.home === b.home && isSame(o, b))).get(b) === true;
    const moved = (a: Thing, b: Thing): boolean => isSame(a, b) && !(a.any === true && stood(b));
    const same = [(a: Thing, b: Thing) => a.home === b.home && isSame(a, b), numbered, moved].reduce((rest, pairs) => unpaired(rest, left, pairs), [...things.filter(stays), ...things.filter((t) => !stays(t))]);
    if (APART.has(kind)) for (const b of left) if (things.some((a) => isSame(a, b))) left.delete(b);
    out.push(
      ...[
        (a: Thing, b: Thing) => a.home === b.home && alike(a, b),
        inPlace(seated),
        alike,
        // Words that a program put others before, as over a comment it made a plain note.
        (a: Thing, b: Thing) => byWords(a) && flatWords(b).includes(flatWords(a)),
        // Another of its kind that nothing in the old file is: it stands in this one's place.
        inPlace((a, b) => a.home === b.home),
      ].reduce((rest, pairs) => (ITSELF.has(kind) ? rest : unpaired(rest, left, pairs)), same.filter(stays)),
    );
  }
  const gone = out.filter((t) => byWords(t) || !changedIn(was, now)(t));
  const drawn = Map.groupBy(gone.filter(isDrawn), (t) => t.home);
  return gone.filter((t) => !isDrawn(t) || (drawn.get(t.home)?.length ?? 0) >= DRAWING);
}

/** The answers that notes had and have no more, where the notes stand; one that was worded anew is not gone. */
export function answersGone(was: Holding, now: Holding): Thing[] {
  const answers = (t: Thing): string[] => (t.answers ?? []).filter((a) => a !== "");
  const stand = Map.groupBy(now.things.filter(isNote), (t) => `${t.home} ${t.same}`);
  const had = Map.groupBy(was.things.filter(isNote), (t) => `${t.home} ${t.same}`);
  return [...had].flatMap(([key, notes]) => {
    const [olds, news] = [notes.flatMap(answers), (stand.get(key) ?? []).flatMap(answers)];
    const [first] = notes;
    if (first === undefined || (stand.get(key)?.length ?? 0) < notes.length || news.length >= olds.length) return [];
    return olds.filter((a) => !news.includes(a)).map((a): Thing => ({ kind: "answer", home: first.home, same: a, words: a, place: first.words === "" ? "" : `to "${cut(first.words, QUOTED)}"`, beside: [] }));
  });
}

/** "the chart "Spend" at H2", "14 comments ("Check this" at B4, … and 11 more)". */
function phrase(kind: ThingKind, things: readonly Thing[], homes: boolean): string {
  const { one, many } = KINDS[kind];
  const named = things.map((t) => {
    const words = t.words === "" ? "" : ` "${cut(t.words, kind === "line" ? LINE : QUOTED)}"`;
    const place = [t.place, ...(homes ? [`on ${t.home}`] : [])].filter((x) => x !== "").join(" ");
    return `${words}${place === "" ? "" : ` ${place}`}`;
  });
  if (things.length === 1) return `${one}${named[0] ?? ""}`;
  const some = [...new Set(named.map((n) => n.trim()).filter((n) => n !== ""))].slice(0, NAMED);
  // Three by one person are "by Ada", not "by Ada and 2 more".
  const more = named.filter((n) => !some.includes(n.trim())).length;
  const list = `${some.join(", ")}${more > 0 && some.length > 0 ? ` and ${more} more` : ""}`;
  return `${things.length} ${many}${list === "" ? "" : ` (${list})`}`;
}

/** One thing with its home: 'the picture "The slip" on slide 4'. */
export const thingSaid = (t: Thing): string => phrase(t.kind, [t], true);

/** Things of one kind and one home: '14 comments ("Check this" at B4, … and 11 more)'. */
export const thingsSaid = (kind: ThingKind, things: readonly Thing[]): string => phrase(kind, things, false);

const GONE = "gone ";
export const keyOf = (things: readonly Pick<Thing, "kind" | "home" | "same">[]): string => `${GONE}${things.map((t) => `${t.kind} ${t.home} ${t.same}`).toSorted().join("|")}`;
/** What a finding says is gone, in the pieces its key names them by, which a thing's own words may cut further; none where it says something else. */
const goneIn = ({ key }: Pick<Finding, "key">): readonly string[] => (key.startsWith(GONE) ? key.slice(GONE.length).split("|") : []);
export const saysGone = (f: Finding): boolean => goneIn(f).length > 0;
/** Whether all that a finding says is gone is among `things`. */
export function goneAmong(things: readonly Pick<Thing, "kind" | "home" | "same">[]): (f: Finding) => boolean {
  const known = new Set(things.flatMap((t) => goneIn({ key: keyOf([t]) })));
  return (f) => saysGone(f) && goneIn(f).every((piece) => known.has(piece));
}
const rankOf = (things: readonly Thing[]): 1 | 2 | 3 =>
  things.map((t) => KINDS[t.kind].rank).reduce((a, b) => (b < a ? b : a), 3);

/**
 * What is gone, a finding a home with all it lost; a kind gone from more than HOMES homes is one finding of its own.
 * `joined`: the old file is one of several that the new one was joined from. A template's note that asks to be deleted is
 * gone as it should be; a comment that asks so speaks of the text.
 */
export function goneSaid(lost: readonly Thing[], joined = false): Finding[] {
  const gone = lost.filter((t) => (!joined || JOINED.has(t.kind)) && (t.kind === "comment" || !isGuidance(t.words)));
  const kinds = [...Map.groupBy(gone, (t) => t.kind)];
  const wide = kinds.filter(([, things]) => new Set(things.map((t) => t.home)).size > HOMES);
  const wideKinds = new Set(wide.map(([kind]) => kind));
  const homes = Map.groupBy(gone.filter((t) => !wideKinds.has(t.kind)), (t) => t.home);
  return [
    ...[...homes].map(([home, things]): Finding => {
      const phrases = [...Map.groupBy(things, (t) => t.kind)].map(([kind, ts]) => phrase(kind, ts, false));
      const n = things.length + (things[0] !== undefined && KINDS[things[0].kind].several ? 1 : 0);
      return {
        ...{ key: keyOf(things), at: home, rank: rankOf(things), fix: "", gone: things },
        seen: `${listed(phrases)} ${n === 1 ? "is" : "are"} gone`,
      };
    }),
    ...wide.map(([kind, things]): Finding => ({
      ...{ key: keyOf(things), rank: rankOf(things), fix: "", gone: things },
      at: `${new Set(things.map((t) => t.home)).size} places`,
      seen: `${phrase(kind, things, true)} are gone`,
    })),
  ];
}
