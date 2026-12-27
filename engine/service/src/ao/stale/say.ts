// What a save left untrue, in words: where the old value or the total stands with the words there, what a reader sees
// and what to write. A receipt says each once; the record of a file's faults keeps them while they stand.
import { plural } from "@agentic-office/contracts/view";
import { offAgenda, type OffAgenda } from "./agenda.ts";
import { behindIn, type Behind } from "./behind.ts";
import { changesOf } from "./changed.ts";
import { citedIn, type Cited } from "./cited.ts";
import { misCited, type MisCited } from "./cites-converted.ts";
import { toldOfRows, type ToldOf } from "./told-of-rows.ts";
import { blocksOf, miscountedIn, type Miscounted } from "./counts.ts";
import { undrawnIn, type Undrawn } from "./drawn.ts";
import { unleftIn, type Unleft } from "./less.ts";
import { minutesOff, type MinuteOff } from "./minutes.ts";
import { halfMoved, underOldHead } from "./moved-on.ts";
import { misconvertedIn, type Misconverted } from "./misconverted.ts";
import { misnamedIn, versionsApart, type FileNames, type Misnamed, type VersionsApart } from "./named.ts";
import { figuresIn, isShort } from "./figures.ts";
import { sentenceAt, type Place } from "./places.ts";
import { astrayIn, type Astray } from "./pointers.ts";
import { outrankedByFigure, outrankedIn, type Outranked } from "./ranked.ts";
import { unsharedIn, type Unshared } from "./shared-out.ts";
import { standingIn, type Left, type Standing } from "./standing.ts";
import { resultsLost, wrongSumsIn, type Wrong } from "./printed-sums.ts";
import { unkeptIn, type Unkept } from "./kept-relation.ts";
import { unmadeIn, type Unmade } from "./products.ts";
import { guidanceLeft, openIn, promptsLeft, standInsIn, toFillIn, type PromptLeft, type StandIn } from "./stand-ins.ts";
import { columnsOff, type ColumnOff } from "./kept-columns.ts";
import { unsaidIn, type Unsaid } from "./own-words.ts";
import { unsaidAcross } from "./across.ts";
import { ofLettersIn, type OfLetter } from "./letters.ts";
import { unkeyedIn, type Unkeyed } from "./keys.ts";
import { unmarkedIn } from "./marked.ts";
import { unscaledIn, type Unscaled } from "./scaled.ts";
import { unnamedIn, type Unnamed } from "./by-name.ts";
import { leavesIn, type Leaves } from "./leaves.ts";
import { lineRows, sameRuns } from "./line-rows.ts";
import { measuredUnsummed } from "./measured-sums.ts";
import { unstatIn } from "./typed-stats.ts";
import { tonguesApart, type TonguesApart } from "./two-tongues.ts";
import { tiesBroken, type TieBroken } from "./label-ties.ts";
import { worksAstray, type WorkOff } from "./works.ts";
import { wrongWays, type WrongWay } from "./wrong-way.ts";
import { outOfTimeIn, type OutOfTime } from "./items-in-time.ts";
import { undaysIn } from "./plans.ts";
import { outOfReach, type OutOfReach } from "./reach.ts";
import { namedApartIn, type NamedApart } from "./named-apart.ts";
import { untimedIn, type Untimed } from "./slots.ts";
import { atCell, labelIn, underTotals, unsummedIn, type Under, type Unsummed } from "./sums.ts";
import { termsAmiss, type Term } from "./terms.ts";
import { turnedDown, type TurnedDown } from "./turned-down.ts";

export interface Untrue {
  /** Stays while the fault does. */
  readonly key: string;
  /** Its places with the words there. */
  readonly at: string;
  /** What a reader sees there. */
  readonly seen: string;
  /** What puts it right, a sentence without its stop. */
  readonly fix: string;
  /** The worst first: 1 where the page reads wrong, 2 where it lacks a row, 3 where only a property or alt text is wrong. */
  readonly rank: 1 | 2 | 3;
  /** All three as the receipt says them; "" for what only the end of the work names, as a later save may well mend it. */
  readonly line: string;
  /** Said however many others there are, as another line of the receipt was left out for it. */
  readonly always?: boolean;
  /** Of a total that is no sum any more, the figures the work wrote, with the total: no fault where they were given so. */
  readonly figures?: readonly string[];
  /** Of two that agree no more, a total and what its rows come to, a row and its clause, what the one left says and what the other: a reply that gives the one beside the other says as much. */
  readonly apart?: readonly [says: string, comes: string];
  /** Of a long figure that the file had in both places: what to do where nothing says which of the two is right. */
  readonly agree?: string;
}

/** Lines a receipt says; the rest are counted. */
const SAID = 3;
/** Places one line names. */
const PLACES = 5;
/** Typed references one line names. */
const MOVED = 5;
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

function where({ place, at, text }: Pick<Left, "place" | "at" | "text">, column: number | null = null): string {
  // One cell of a row alone is told with what its row starts with.
  const lead = place.label === undefined || place.label === "" ? "" : `${place.label} | `;
  return `${column === null ? place.at : atCell(place, column)} ("${snippet(lead + place.text, lead.length + at, text.length)}")`;
}
const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/** What to do about places no line of the folder writes. */
const LINELESS = "change it in the saved file's XML, or say in your reply that it stays";

/** What stands in the same places, said as one. */
function together(all: readonly Standing[]): Standing[][] {
  const by = new Map<string, Standing[]>();
  for (const s of all) {
    const places = s.left.map((l) => l.place.id).join(" ");
    by.set(places, [...(by.get(places) ?? []), s]);
  }
  return [...by.values()];
}

/** Where the new value stands. */
const newIn = (s: Standing): string =>
  s.row !== undefined
    ? `the new row in ${s.row.at}`
    : s.changed.length === 1
      ? (s.changed[0]?.at ?? "")
      : `${s.changed.length} places`;
const madeOf = (s: Standing): string =>
  s.row === undefined ? `"${s.was}", changed to "${s.now}" in ${newIn(s)}` : `"${s.was}", which ${newIn(s)} makes "${s.now}"`;
/** Where the new values stand, each place once with all of its own. */
const nowSaid = (group: readonly Standing[]): string =>
  listed(
    [...Map.groupBy(group, (s) => `${newIn(s)} now ${s.row === undefined && s.changed.length > 1 ? "say" : "says"}`)].map(([says, all]) => `${says} ${listed(all.map((s) => `"${s.now}"`))}`),
  );

/** A table's figure that a sentence no longer quotes, as likely the right one of the two. */
const quoted = (s: Standing): boolean =>
  s.kind === "figure" && s.left.every((l) => l.place.kind === "row") && s.changed.every((p) => p.kind !== "row");

/** Digits past which no two places have one figure by chance. */
const LONG = 4;
const digitsOf = (figure: string): string => figure.replace(/\D/gu, "").replace(/^0+/u, "");
/** Whether it is a sum in thousands or millions, "£1.5m", as long as "£1,500,000" where the words speak of one thing. */
const isShortSum = (s: Standing): boolean => s.akin === true && figuresIn(s.was).some((f) => isShort(f) && f.text === s.was && digitsOf(f.n).length > 1);
const isLong = (s: Standing): boolean => s.present === true && s.quoted !== true && s.row === undefined && (digitsOf(s.was).length >= LONG || s.back === true || isShortSum(s));

function standingUntrue(group: readonly Standing[]): Untrue {
  const left = group.flatMap((s) => s.left);
  const places = group[0]?.left ?? [];
  const lines = places.filter((l) => l.place.lineless !== true);
  const all = [...lines, ...places.filter((l) => l.place.lineless === true)];
  const more = all.length - PLACES;
  const at = listed([
    ...all.slice(0, PLACES).map(where),
    ...(more > 0 ? [`${plural(more, "more place")}, which the next receipt names once these are right`] : []),
  ]);
  const one = group.length === 1;
  const forms = listed([...new Set(left.filter((l) => l.place.lineless !== true).map((l) => `"${l.now}"`))]);
  const write =
    one && group.every(quoted)
      ? `make the two agree: ${forms} there, or "${group[0]?.was ?? ""}" again in ${group[0]?.changed.length === 1 ? "the other" : "the others"}`
      : `write ${forms} there, unless ${one ? `it means another ${group[0]?.kind ?? ""}` : "they mean other things"}`;
  const none = `${lines.length === 0 ? "no line of the folder holds it" : "what no line of the folder holds"}: ${LINELESS}`;
  const fix = capital([...(lines.length === 0 ? [] : [write]), ...(lines.length === all.length ? [] : [none])].join("; "));
  const was = listed(group.map((s) => `"${s.was}"`));
  const still = all.length === 1 ? "it still says" : "they still say";
  return {
    key: `${group.every((s) => s.quoted === true) ? "quoted" : "standing"} ${was} ${all.map((l) => l.place.id).join(" ")}`,
    at,
    seen: `${still} ${was}, where ${nowSaid(group)}`,
    fix,
    rank: all.every((l) => l.place.kind === "unseen") ? 3 : 1,
    line: `${group.map(madeOf).join(", and ")}, still ${one ? "stands" : "stand"} in ${at}. ${fix}.`,
    ...(group.every(isLong) ? { agree: `Make them agree, unless ${one ? "it means another figure" : "they mean other things"}` } : {}),
  };
}

/**
 * What to do about a sum that does not work out. No figure to write: which of them is wrong is not in the file, and one
 * published so was changed to agree.
 */
const GIVEN = "Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply";

const capital = (s: string): string => s.slice(0, 1).toUpperCase() + s.slice(1);

/** Places that give a total again which one line names. */
const AGAIN = 2;
/** Where else a long total stood before and stands still, as "the sum of the values in Schedule 1": whoever puts one right has to know of the others. */
function againIn({ place, shows }: Pick<Unsummed, "place" | "shows">, { before, after }: Both): string {
  if (digitsOf(shows).length < LONG) return "";
  const whole = (p: Place): number => {
    for (let at = p.text.indexOf(shows); at >= 0; at = p.text.indexOf(shows, at + 1)) if (!/[\d.,]/u.test(p.text[at - 1] ?? "") && !/^[.,]?\d/u.test(p.text.slice(at + shows.length))) return at;
    return -1;
  };
  const had = new Set(before.filter((p) => whole(p) >= 0).map((p) => p.id));
  const all = after.filter((p) => p.id !== place.id && p.lineless !== true && had.has(p.id) && whole(p) >= 0);
  const more = all.length - AGAIN;
  return all.length === 0 ? "" : `; "${shows}" stands in ${listed([...all.slice(0, AGAIN).map((p) => where({ place: p, at: whole(p), text: shows })), ...(more > 0 ? [plural(more, "more place")] : [])])} too`;
}

function sumUntrue({ place, column, shows, adds, rows: [first, last], isPart, figures }: Unsummed, words: Both): Untrue {
  const at = where({ place, at: place.text.lastIndexOf(shows), text: shows }, column);
  const [top, end] = [atCell(first, column), atCell(last, column)];
  // Rows no reader can tell apart by their place are named by what they are called, where they are not all above the total.
  const [from, to] = isPart && top === end ? [labelIn(first), labelIn(last)].map((l) => `"${l.trim()}"`) : [top, end];
  const rows = from === to ? "the rows above it" : `the rows from ${from} to ${to}`;
  const was = `was the sum of ${rows} and no longer is: they add up to ${adds}${againIn({ place, shows }, words)}`;
  return { key: `sum ${place.id} ${shows}`, at, seen: `"${shows}" ${was}`, fix: GIVEN, rank: 1, line: `"${shows}" in ${at} ${was}. ${GIVEN}.`, figures, apart: [shows, adds] };
}

function leftUntrue({ place, column, shows, of: [x, y], by, makes, rows, figures }: Unleft): Untrue {
  const at = where({ place, at: place.text.lastIndexOf(shows), text: shows }, column);
  const [a, b] = rows.map((r) => `"${labelIn(r).trim()}"`);
  const was = by === "less" ? `was ${a} less ${b} and no longer is: ${x} less ${y} makes ${makes}` : `was ${a} and ${b} together and no longer is: ${x} and ${y} make ${makes}`;
  return { key: `sum of two ${place.id} ${shows}`, at, seen: `"${shows}" ${was}`, fix: GIVEN, rank: 1, line: `"${shows}" in ${at} ${was}. ${GIVEN}.`, figures, apart: [shows, makes] };
}

function unsharedUntrue({ rows: [first, last], column, adds, was, now, places }: Unshared): Untrue {
  const at = where({ place: first, at: 0, text: "" }, column);
  const seen = `the rows from it to "${labelIn(last).trim()}" still add up to ${adds}, where ${places.length === 1 ? `${places[0]?.at ?? ""} says` : `${places.length} places say`} "${now}" now`;
  const fix = "Share out the new figure there, or, if the rows are to stay as they are, name this in your reply";
  return { key: `shared out ${first.id} ${column}`, at, seen, fix, rank: 1, line: `${at}: ${seen}. ${fix}.`, apart: [was, now] };
}

/** Parts of a programme that one line names. */
const PARTS = 3;

function untimedUntrue({ kind, isDays, column, parts }: Untimed): Untrue {
  const [first] = parts;
  const at = first === undefined ? "" : where({ place: first.place, at: 0, text: "" }, column);
  const named = (name: string): string => (name === "" ? "the part" : `"${snippet(name, 0, 0)}"`);
  const when = isDays ? "on" : "at";
  const more = parts.length > PARTS ? [`${parts.length - PARTS} more`] : [];
  const each = (of: (p: Untimed["parts"][number]) => string): string => [...parts.slice(0, PARTS).map(of), ...more].join("; ");
  const [seen, fix] = {
    long: [`${each((p) => `${named(p.name)} runs from ${p.begins} to ${p.ends} and is said to take ${p.lasts}`)}, where ${isDays ? "the days of each stage" : "the times of each part"} made its length before`, `Put right the ${isDays ? "days" : "times"} or the length, whichever is wrong`],
    over: [`${each((p) => `${named(p.name)} begins ${when} ${p.begins}, before ${named(p.before)} above it ends ${when} ${p.until}`)}, where each ${isDays ? "stage" : "part"} began as the one above it ended`, "Move one of them and what follows it, or, if two are to run at once, say so in your reply"],
    free: [`${each((p) => `${named(p.name)} begins ${when} ${p.begins}, and ${named(p.before)} above it ends ${when} ${p.until}`)}, where each ${isDays ? "stage" : "part"} began as the one above it ended: the time between is nobody's now`, "Give it to one of them or move what follows, or, if it is to stay free, say so in your reply"],
  }[kind] as [string, string];
  return { key: `${kind === "free" ? "gap" : kind === "over" ? "clash" : "slots"} ${first?.place.id ?? ""}`, at, seen, fix, rank: 1, line: `${at}: ${seen}. ${fix}.` };
}

/** Rows of a table that one line names. */
const ROWS = 3;

/** An amount that still is what its row made before is as sure a fault as a sum. */
const keyOf = ({ made, by, isAmount, isLeft, rows }: Unkept): string => `${isAmount && isLeft ? "sum of" : "rate"} ${made}|${by}|${rows.map((r) => r.id).join(" ")}`;

function unkeptUntrue(unkept: Unkept): Untrue {
  const { rows, had, made, by, isAmount, now, makes, shows, figures } = unkept;
  const [named, more] = [rows.slice(0, ROWS), rows.length > ROWS ? [`${String(rows.length - ROWS)} more`] : []];
  const isOne = new Set(named.map((r) => r.at)).size === 1 && rows.length > 1;
  const at = isOne ? `${rows[0]?.at ?? ""}s (${listed([...named.map((r) => `"${snippet(r.text, 0, 0)}"`), ...more])})` : listed([...named.map((place) => where({ place, at: 0, text: "" })), ...more]);
  const seen = `"${made}" was ${by} in all ${String(had)} rows that give them, and no longer is ${rows.length === 1 ? "here:" : `in ${String(rows.length)}: in the first,`} ${now} makes ${makes}, not ${shows}`;
  const fix = isAmount ? GIVEN : `Work "${made}" out again there, or, if the figures were given so, leave them and name this in your reply`;
  return { key: keyOf(unkept), at, seen, fix, rank: 1, line: `${capital(at)}: ${seen}. ${fix}.`, figures };
}

/** An amount that a sentence works out is said of a file alone too: the sentence holds all three. */
function madeUntrue({ place, at: from, column, shows, was, now, makes, figures }: Unmade): Untrue {
  const at = where({ place, at: from, text: shows }, column);
  const seen = was === now ? `was ${was}, which makes ${makes}` : `was ${was}, and ${now} makes ${makes}`;
  return { key: `made ${place.id} ${column ?? from}`, at, seen: `"${shows}" ${seen}`, fix: GIVEN, rank: 1, line: `"${shows}" in ${at} ${seen}. ${GIVEN}.`, ...(place.cells === undefined && place.label === undefined ? { agree: GIVEN, figures } : {}) };
}

function unsaidUntrue({ place, at: from, shows, was, now, figures }: Unsaid): Untrue {
  const at = where({ place, at: from, text: shows });
  const seen = `was ${was}, and ${now}`;
  return { key: `said ${place.id} ${from}`, at, seen: `"${shows}" ${seen}`, fix: GIVEN, rank: 1, line: `"${shows}" in ${at} ${seen}. ${GIVEN}.`, figures };
}

/** A figure that a sentence gives of a row by its name, and that the row no longer has. */
function citedUntrue({ place, at: from, shows, row, under, now, isChart }: Cited): Untrue {
  const at = where({ place, at: from, text: shows });
  const seen = `was the figure of "${row}" in ${isChart ? "a chart" : "a table"}${under === "" ? "" : `, under "${under}"`}, which says "${now}" now`;
  return { key: `cited ${place.id} ${from}`, at, seen: `"${shows}" ${seen}`, fix: REACH, rank: 1, line: `"${shows}" in ${at} ${seen}. ${REACH}.` };
}

function toldUntrue({ kind, place, at: from, shows, seen }: ToldOf): Untrue {
  const at = where({ place, at: from, text: shows });
  return { key: `told ${kind} ${place.id} ${from}`, at, seen: `"${shows}" ${seen}`, fix: REACH, rank: 1, line: `"${shows}" in ${at} ${seen}. ${REACH}.` };
}

const REACH = "Make the two agree, or, if these words are meant to stay, name it in your reply";
function minuteUntrue({ place, kind, at: from, shows, seen }: MinuteOff): Untrue {
  const at = where({ place, at: from, text: shows });
  return { key: `minutes ${kind} ${place.id} ${shows}`, at, seen, fix: GIVEN_SO, rank: 1, line: `${at}: ${seen}. ${GIVEN_SO}.` };
}
const GIVEN_SO = "Put it right, or, if it was given so, leave it and name this in your reply";
function misconvertedUntrue({ place, at: from, shows, from: of, makes, had }: Misconverted): Untrue {
  const at = where({ place, at: from, text: shows });
  const [seen, fix] = [`it says "${shows}"${had ? ", as it did before" : ""}, and ${of} is ${makes}`, "Put it right, with what is worked out from it, or name it in your reply"];
  return { key: `misconverted ${shows}`, at, seen, fix, rank: 1, line: `${at}: ${seen}. ${fix}.` };
}
const CITES = "Cite there the works that it cited, or, where that was asked for, name it in your reply";
function citesUntrue({ place, at: from, shows, was, more, less }: MisCited): Untrue {
  const at = where({ place, at: from, text: shows });
  const seen = `where it cited ${snippet(was, 0, was.length)}, ${[...(more.length === 0 ? [] : [`it cites ${listed(more)} as well now`]), ...(less.length === 0 ? [] : [`${listed(less)} ${less.length === 1 ? "is" : "are"} no longer cited`])].join(", and ")}`;
  return { key: `cites ${place.id} ${was}`, at, seen, fix: CITES, rank: 1, line: `${at}: ${seen}. ${CITES}.` };
}
const TURNED = "Say there what holds now, or take the words out";
/** One for each thing turned down, with every place that tells of it as to come. */
function turnedUntrue(all: readonly TurnedDown[]): Untrue[] {
  return [...Map.groupBy(all, (t) => t.of)].map(([of, those]): Untrue => {
    const by = those[0]?.by;
    const says = those[0]?.says ?? "";
    const at = `${listed(those.slice(0, PLACES).map(({ place, at: from, shows }) => where({ place, at: from, text: shows })))}${those.length > PLACES ? ` and ${those.length - PLACES} more places` : ""}`;
    const seen = `${those.length === 1 ? "it tells" : "they tell"} of ${of} as to come, and ${by?.at ?? ""} says "${snippet(says, 0, says.length)}" of that now`;
    return { key: `turned ${of} ${those.map((t) => t.place.id).join(" ")}`, at, seen, fix: TURNED, rank: 1, line: `${at}: ${seen}. ${TURNED}.` };
  });
}
const WAY = "Put right the word or the figure, whichever is wrong";
function wayUntrue({ place, at: from, shows, seen }: WrongWay): Untrue {
  const at = where({ place, at: from, text: shows });
  return { key: `way ${place.id} ${from}`, at, seen, fix: WAY, rank: 1, line: `${at}: ${seen}. ${WAY}.` };
}
function reachUntrue({ place, at: from, shows, kind, isChart, was, now }: OutOfReach): Untrue {
  const at = where({ place, at: from, text: shows });
  const seen = `named the ${kind} of the ${isChart ? "chart" : "table"} by it, ${was.first} to ${was.last}, which runs from ${now.first} to ${now.last} now`;
  return { key: `reach ${place.id} ${from}`, at, seen: `"${shows}" ${seen}`, fix: REACH, rank: 1, line: `"${shows}" in ${at} ${seen}. ${REACH}.` };
}

const LETTER: Readonly<Record<OfLetter["kind"], string>> = {
  greets: REACH,
  title: REACH,
  running: REACH,
  closes: 'Close a letter that greets by name with "Yours sincerely" and any other with "Yours faithfully", or keep it where the person wants it so',
  pronoun: "Make the words agree with the one who is named now, or, if they speak of somebody else, leave them",
  key: "Explain it in the key, or, where nobody said what it stands for, name it in your reply",
};
function letterUntrue({ kind, place, at: from, shows, seen }: OfLetter): Untrue {
  const at = where({ place, at: from, text: shows });
  return { key: `letter ${kind} ${place.id} ${shows}`, at, seen: `"${shows}" ${seen}`, fix: LETTER[kind], rank: kind === "closes" ? 3 : 1, line: `"${shows}" in ${at} ${seen}. ${LETTER[kind]}.` };
}

/** A citation that leads to another work than it did, or to none, and an entry that none leads to. */
function workUntrue({ kind, place, at: from, shows, seen, fix }: WorkOff): Untrue {
  const at = where({ place, at: from, text: shows });
  return { key: `${kind === "uncited" ? "entry" : "works"} ${kind} ${place.id} ${shows}`, at, seen: `"${shows}" ${seen}`, fix, rank: kind === "uncited" ? 3 : 1, line: `"${shows}" in ${at} ${seen}. ${fix}.` };
}

/** A key with more or fewer answers than the questions above it. */
function keyUntrue({ place, questions, answers }: Unkeyed): Untrue {
  const [at, shows] = [where({ place, at: 0, text: place.text.trim() }), place.text.trim()];
  const seen = `has ${answers} answers for ${questions} questions, and had as many as there were`;
  const fix = "Give each question its own answer, by the number it has now";
  return { key: `key ${place.id} ${answers} ${questions}`, at, seen: `"${shows}" ${seen}`, fix, rank: 1, line: `"${shows}" in ${at} ${seen}. ${fix}.` };
}

/** An amount left as it was where the others went up with the number that they are for. */
function scaleUntrue({ place, column, shows, seen, fix, figures }: Unscaled): Untrue {
  const at = where({ place, at: Math.max(0, place.text.indexOf(shows)), text: shows }, column);
  return { key: `scaled ${place.id} ${shows}`, at, seen, fix, rank: 1, line: `${at}: ${seen}. ${fix}.`, figures };
}

/** A day or an amount of a text in two languages that one of them gives anew. */
function tonguesUntrue({ place, column, shows, tongue, beside, gives }: TonguesApart): Untrue {
  const at = where({ place, at: Math.max(0, place.text.indexOf(shows)), text: shows }, column);
  const seen = `the ${tongue} gives "${shows}" and the ${beside} gives ${gives} now, where both gave the same`;
  return { key: `tongues ${place.id} ${shows}`, at, seen, fix: "Write it alike in both languages", rank: 1, line: `${at}: ${seen}. Write it alike in both languages.` };
}

function tieUntrue({ place, at: from, column, shows, other, otherAt, gives }: TieBroken): Untrue {
  const at = where({ place, at: from, text: shows }, column);
  const seen = `it gives "${shows}" yet, and ${where({ place: other, at: otherAt, text: gives })} gives "${gives}" now, where both gave the same`;
  return { key: `tie ${place.id} ${shows}`, at, seen, fix: REACH, rank: 1, line: `${at}: ${seen}. ${REACH}.`, apart: [shows, gives] };
}

/** A part named by a heading that has another name now, or none. */
function unnamedUntrue({ place, at: from, name, now }: Unnamed): Untrue {
  const at = where({ place, at: from, text: name });
  const [seen, fix] = now === null ? [`it names "${name}", and no heading has that name any more`, "Name the part it means now, or take the words out"] : [`it names "${name}", and that heading reads "${now}" now`, "Write the name it has now"];
  return { key: `by name ${place.id} ${name}`, at, seen, fix, rank: 2, line: `${at}: ${seen}. ${fix}.` };
}

/** Terms whose definitions are gone that one line names. */
const TERMS = 3;
/** The terms that a contract defines and does not use, a line for each, and those that it uses and does not define, all in one. */
function termsUntrue(all: readonly Term[]): Untrue[] {
  const { undefined: gone = [], other = [] } = Object.groupBy(all, (t) => (t.kind === "undefined" ? "undefined" : "other"));
  const said = ([first]: readonly Term[], key: string, seen: string, fix: string, rank: 1 | 2): Untrue[] => {
    if (first === undefined) return [];
    const at = where({ place: first.place, at: first.at, text: first.term });
    return [{ key: `term ${key}`, at, seen, fix, rank, line: `${at}: ${seen}. ${fix}.` }];
  };
  const [one] = gone;
  const more = gone.length - TERMS;
  const names = listed([...gone.slice(0, TERMS).map((t) => `"${t.term}"`), ...(more > 0 ? [`${more} more`] : [])]);
  return [
    ...said(
      gone,
      `undefined ${gone.map((t) => t.term).join("|")}`,
      gone.length === 1 ? `${one?.uses === 1 ? "it uses" : `it and ${plural((one?.uses ?? 0) - 1, "more place")} use`} the term ${names}, whose definition is gone` : `the text goes on using the terms ${names}, whose definitions are gone`,
      gone.length === 1 ? "Put the definition back, or write there what is meant" : "Put the definitions back, or write there what is meant",
      1,
    ),
    ...other.flatMap((t) => {
      const small = t.inSmall ? `, but for "${t.term.toLowerCase()}" in small letters` : "";
      return t.kind === "unused"
        ? said([t], `unused ${t.term}`, `it defines "${t.term}", and nothing in the text uses that term any more${small}`, "Take the definition out, or name it in your reply", 2)
        : said([t], `idle ${t.term}`, `it defines "${t.term}", and nothing in the text uses that term${small}`, "Write the term where it is meant, or take the definition out", 2);
    }),
  ];
}

/** A figure that another leaves by the sentence's own words, and that did not go with it. */
function leavesUntrue({ place, at: from, words, shows, was, now }: Leaves): Untrue {
  const at = where({ place, at: from, text: shows });
  const [seen, fix] = [`it still says "${words}", and the figure that this hangs on went from ${was} to ${now}`, "Work it out anew, or say in your reply that it is open"];
  return { key: `leaves ${shows}`, at, seen, fix, rank: 1, line: `${at}: ${seen}. ${fix}.`, figures: [shows] };
}

const COLUMN_OFF: Readonly<Record<ColumnOff["kind"], string>> = {
  shares: "Make them add up to the whole again, or, if these figures were given so, leave them and name this in your reply",
  twice: "Give one of the rows a number of its own, or, if both are meant to have this one, name it in your reply",
  turned: "Put right the one that is wrong, or, if both were given so, leave them and name this in your reply",
  order: "Put the row at its place by its day, or, if it is meant to stand there, name it in your reply",
  counted: "Number the rows one by one again, or, if this number is meant, name it in your reply",
  bands: "Make the bounds follow one another again, or, if they were given so, leave them and name this in your reply",
  once: "Put right the one that is wrong, or, if both are meant, name it in your reply",
  balance: "Reckon it and the rows under it anew, or, if these figures were given so, leave them and name this in your reply",
  ages: "Put right the one that is wrong, or, if both were given so, leave them and name this in your reply",
  run: "Reckon it anew, or, if these figures were given so, leave them and name this in your reply",
  due: "Set it by the day it hangs on, or, if this one was given so, leave it and name this in your reply",
  twin: "Write in the first column what tells the rows apart, or, if nothing may, one column is enough; if both are meant so, name it in your reply",
  places: "Give the places anew, or, if these were given so, leave them and name this in your reply",
};
const IN_TIME = "Put it at its place by its day, or, if the day is not the one meant, put that right; if both are meant so, name it in your reply";
function outOfTimeUntrue({ place, shows, beside, isLate }: OutOfTime): Untrue {
  const at = where({ place, at: Math.max(0, place.text.indexOf(shows)), text: shows });
  const seen = `the items stood in the order of their days, and "${shows}" stands ${isLate ? "before" : "after"} "${beside}"`;
  return { key: `out of time ${place.id} ${shows}`, at, seen, fix: IN_TIME, rank: 3, line: `${at}: ${seen}. ${IN_TIME}.` };
}
function columnUntrue({ kind, place, column, shows, seen, figures }: ColumnOff): Untrue {
  const at = where({ place, at: Math.max(0, place.text.indexOf(shows)), text: shows }, column);
  return { key: `column ${kind} ${place.id} ${shows}`, at, seen, fix: COLUMN_OFF[kind], rank: kind === "order" || kind === "twin" ? 3 : 1, line: `${at}: ${seen}. ${COLUMN_OFF[kind]}.`, ...(figures === undefined ? {} : { figures }) };
}

const OWN_ADDRESS = "Write the address of the one who is named now; where nobody gave it, leave this one and name it in your reply";
const OWN_SHORT = "Make the short form and the name agree wherever they stand; where nobody said which short form is to be, name it in your reply";
/** An address or a short form beside another name than its own. The first of each kind with how many more. */
function apartUntrue(all: readonly NamedApart[]): Untrue[] {
  return [...Map.groupBy(all, (a) => a.kind).entries()].flatMap(([kind, found]): Untrue[] => {
    const [first] = found;
    if (first === undefined) return [];
    const [at, more] = [where({ place: first.place, at: first.at, text: first.shows }), found.length - 1];
    const seen = `${kind === "address" ? `is the address of ${first.was}, and the file names ${first.now} there now` : `was short for "${first.was}", and "${first.now}" stands before it now`}${more === 0 ? "" : `; so ${more === 1 ? "does one more" : `do ${more} more`}: ${listed(found.slice(1, 1 + SAID).map((f) => `"${f.shows}"`))}${more > SAID ? " and others" : ""}`}`;
    const fix = kind === "address" ? OWN_ADDRESS : OWN_SHORT;
    return [{ key: `apart ${kind} ${found.map((f) => f.shows).join(" ")}`, at, seen: `"${first.shows}" ${seen}`, fix, rank: 1, line: `"${first.shows}" in ${at} ${seen}. ${fix}.` }];
  });
}

/** Amounts that others no longer make, and what each row of a table kept: one row by its own figures, several as one. */
function madeAnew(made: readonly Unmade[], unkept: readonly Unkept[]): Untrue[] {
  const kept = (u: Unmade): Unkept | undefined => unkept.find((k) => k.isAmount && k.rows.some((r) => r.id === u.place.id));
  const alone = unkept.filter((k) => k.rows.length === 1 && made.some((u) => kept(u) === k));
  return [
    ...unkept.filter((k) => !alone.includes(k)).map(unkeptUntrue),
    ...made.flatMap((u): Untrue[] => {
      const [said, k] = [madeUntrue(u), kept(u)];
      if (k === undefined) return [said];
      return alone.includes(k) ? [{ ...said, key: keyOf(k), agree: GIVEN, figures: k.figures }] : [];
    }),
  ];
}

const NAMED = 60;
/** The first words of a place a reference names. */
const opening = (text: string): string => {
  const line = text.replace(/\s+/gu, " ").replace(/^\s*\d+(?:\.\d+)*[.)]?\s+/u, "").trim();
  return line.length <= NAMED ? line : `${line.slice(0, line.lastIndexOf(" ", NAMED))}…`;
};

/** A reference with the first words of what it names, which a slide of pictures has none of. */
const names = ({ text, named }: Astray): string => (opening(named) === "" ? `what "${text}" names` : `"${text}" names "${opening(named)}", which`);

/** Typed references to what stands under another number now, said as one, and each to what is gone. */
function astrayUntrue(all: readonly Astray[]): Untrue[] {
  const moved = all.filter((a) => a.now !== null);
  const [first] = moved;
  // Places that read the same with the same to write are told once, with how many they are.
  const alike = [...Map.groupBy(moved.slice(0, MOVED), where)].map(([words, found]) => {
    const nows = [...Map.groupBy(found, (a) => a.place.id).values()].map((of) => of.map((a) => `"${a.now ?? ""}"`));
    const same = new Set(nows.map((of) => of.join())).size === 1;
    return { words: nows.length > 1 && same ? `${words}, ${nows.length} alike` : words, writes: same ? (nows[0] ?? []) : nows.flat() };
  });
  const at = listed([
    ...alike.map((a) => a.words),
    ...(moved.length > MOVED ? [plural(moved.length - MOVED, "more place")] : []),
  ]);
  const writes = alike.flatMap((a) => a.writes);
  const one = writes.length === 1 && moved.length <= MOVED;
  const [seen, fix] =
    one && first !== undefined
      ? [`${names(first)} has another number now`, `Write ${writes.join("")} there`]
      : ["the numbers they name stand for other items now", `Write ${listed(writes)} there, in that order`];
  const line = one ? `${at}: ${seen}. ${fix}.` : `Typed references in ${at}: ${seen}. ${fix}.`;
  const key = `moved ${moved.map((a) => `${a.place.id} ${a.at}`).join(" ")}`;
  return [
    ...(first === undefined ? [] : [{ key, at, seen, fix, rank: 1, line } as const]),
    ...all.flatMap((a): Untrue[] => {
      if (a.now !== null) return [];
      const [here, said] = [where(a), `${names(a)} this work took out`];
      const mend = "Name what holds now, or take the words out";
      return [{ key: `gone ${a.place.id} ${a.at}`, at: here, seen: said, fix: mend, rank: 1, line: `${here}: ${said}. ${mend}.` }];
    }),
  ];
}

function miscountedUntrue({ place, at, text, was, now }: Miscounted): Untrue {
  const here = where({ place, at, text });
  const seen = `it counts ${was}, and there ${now === 1 ? "is" : "are"} ${now} since this work`;
  const fix = "Make it agree, unless it counts something else";
  return { key: `count ${place.id} ${at}`, at: here, seen, fix, rank: 1, line: `${here}: ${seen}. ${fix}.` };
}

/** A chart's series that drew a table and draws other figures than it shows now. */
function undrawnUntrue({ series, row, of, draws, says, more }: Undrawn): Untrue {
  const at = `${series.at} (series "${series.cells?.[0] ?? ""}")`;
  const rest = more === 0 ? "" : `, and so for ${plural(more, "more value")}`;
  const seen = `it drew the table's figures and no longer does: ${of} is ${draws} in the chart and ${says} in ${row.at}${rest}`;
  const fix = "Write the same figures in both";
  return { key: `drawn ${series.id}`, at, seen, fix, rank: 1, line: `${at}: ${seen}. ${fix}.` };
}

function agendaUntrue({ place, slide, title, kind }: OffAgenda): Untrue {
  const at = where({ place, at: 0, text: "" });
  const said = {
    renamed: [`it was the title of slide ${slide}, which is "${title}" now`, "Write that there"],
    gone: ["the agenda names a slide there that is gone", "Take the line out, or name the slide that says it now"],
    missing: [`the agenda ends there and lists every slide but the new slide ${slide}, "${title}"`, "Give it its line, or say in your reply that it stays off"],
    order: [`the agenda has it before "${title}", which is slide ${slide} now and comes first`, "Put the agenda's lines in the order of the slides"],
  } as const;
  const [seen, fix] = said[kind];
  return { key: `agenda ${place.id} ${title}`, at, seen, fix, rank: kind === "missing" ? 2 : 1, line: `${at}: ${seen}. ${fix}.` };
}

function outrankedUntrue({ place, at: from, part, most, value, now, over, isChart }: Outranked): Untrue {
  const at = where({ place, at: from, text: "" });
  const seen = `it calls "${part}" the ${most ? "largest" : "smallest"}, which is ${value} in the ${isChart ? "chart" : "table"} now, and "${now}" is ${over}`;
  const fix = `Write what the ${isChart ? "chart" : "table"} shows`;
  return { key: `ranked ${place.id} ${part}`, at, seen, fix, rank: 1, line: `${at}: ${seen}. ${fix}.` };
}

/** A stamp of a review, which a change of the words alone is not. */
const REVIEW = /last review|reviewed|geprüft|relect|revisad|gecontroleerd|granskad/iu;

/** A record of versions, or a stamp of the last change, that does not know of the work. */
function behindUntrue({ place, kind, of, version, down }: Behind): Untrue {
  const at = where({ place, at: 0, text: "" });
  const beside = `${down ? "above" : "under"} it`;
  const none = "or say in your reply that it has none";
  const review = REVIEW.test(place.text) ? " if this work was such a review" : ", and the new version if it has one";
  const [seen, fix] =
    kind === "stamp"
      ? ["it does not know of what this work changed", `Write the new date there${review}, ${none.replace("has none", "stays")}`]
      : version === null
        ? ["the record of versions ends there, with no row for this work", `Write one ${beside} with the version, the date and what changed, ${none}`]
        : [`the record of versions ends there, and ${of === null ? "the file" : `"${of}"`} now calls itself ${version}`, `Write a row for ${version} ${beside}, ${none}`];
  return { key: `behind ${place.id} ${version ?? ""}`, at, seen, fix, rank: 2, line: `${at}: ${seen}. ${fix}.` };
}

/** A name and pages that give two versions, each told with the name to go by: which of the two is right is in what was asked for. */
function misnamedUntrue({ older, name, pages, at }: Misnamed): Untrue {
  const [places, key] = [placesOnce(at.map((a) => where(a))), `named ${name} ${pages}`];
  return older === "pages"
    ? { key, at: places, seen: `the file's name says ${name}, and it still calls itself ${pages} there`, fix: "Write the version it is now there, or name the file by the one it is", rank: 2, line: "" }
    : { key, at: "the file's name", seen: `it still says ${name}, and the file calls itself ${pages} now: ${places}`, fix: `Save it under a name that says ${pages}, with the ${name} file as it was beside it, unless the request says to keep the name`, rank: 2, line: "" };
}

/** A new version in the title, and headers or footers that give the one before. */
function versionsUntrue({ now, here, left }: VersionsApart): Untrue {
  const at = where(here);
  const old = left[0]?.text ?? "";
  const seen = `it gives version ${now} now, and ${old} still stands in ${placesOnce(left.map((a) => where(a)))}`;
  return { key: `versions ${old}`, at, seen, fix: `Write ${now} there too`, rank: 1, line: "" };
}

/** Places as a list, those that read the same once with how many they are. */
const placesOnce = (all: readonly string[]): string =>
  listed([...Map.groupBy(all, (t) => t)].map(([t, same]) => (same.length === 1 ? t : `${t}, ${same.length} alike`)));

const standsIn = (all: readonly StandIn[]): string => placesOnce(all.map((s) => where(s, s.column)));
const eachQuoted = (texts: readonly string[]): string => listed(texts.map((t) => `"${t}"`));

/** Words nobody means to leave, all as one. A model told only to write the real ones made them up. */
function leftOver(all: readonly StandIn[]): Untrue {
  const texts = [...new Set(all.map((s) => s.text))];
  const seen = `${eachQuoted(texts)} still ${texts.length === 1 ? "stands" : "stand"} there for the real words`;
  const fix = "Write those that the request or the file gives, make none up, leave the rest as they stand, and name them in your reply";
  return { key: `stand-ins ${texts.join("|")}`, at: standsIn(all), seen, fix, rank: 2, line: "" };
}

/** Words that say openly that something is not known yet, all as one: no fault of the file where the reply names them. */
function openStill(all: readonly StandIn[]): Untrue {
  const words = [...new Set(all.map(openIn))];
  const seen = `${eachQuoted(words)} ${words.length === 1 ? "stands" : "stand"} there for what is not known yet`;
  const fix = "Write it only if the request or the file gives it; else leave it as it stands and name it in your reply. Never make one up";
  return { key: `still open ${words.join("|")}`, at: standsIn(all), seen, fix, rank: 3, line: "" };
}

/** A prompt left where others that read the same were filled in, those that read the same as one. */
function promptUntrue(all: readonly PromptLeft[]): Untrue {
  const [text, filled, as] = [all[0]?.text ?? "", all[0]?.filled ?? 0, all[0]?.as ?? null];
  const seen = `"${text}" still stands there, where ${filled === 1 ? "another was" : `${filled} others were`} filled in${as === null ? "" : ` as "${as}"`}`;
  const it = all.length === 1 ? "it" : "them";
  const fix = as !== null ? "Write that there too, or name it in your reply where it is to wait" : `Fill ${it} in only where the request or the file gives the words; else leave ${it} and name ${it} in your reply. Never make one up`;
  return { key: `prompt ${text}`, at: placesOnce(all.map((s) => where(s))), seen, fix, rank: 2, line: "" };
}

/** A template's word to whoever fills it in, at every place that still has it. */
function guidanceUntrue(all: readonly StandIn[]): Untrue {
  const text = all[0]?.text ?? "";
  const ats = [...new Set(all.map((s) => s.place.at))];
  const more = ats.length - PLACES;
  return {
    key: `guidance ${text}`,
    at: all.length === 1 ? all.map((s) => where(s)).join("") : `${listed([...ats.slice(0, PLACES), ...(more > 0 ? [`${more} more`] : [])])}${ats.length === all.length ? "" : `, ${all.length} times`}`,
    seen: `the template's own words to whoever fills it in still stand there: "${text.replace(/[.!]$/u, "")}"`,
    fix: "Take them out, with the rest of that guidance",
    rank: 1,
    line: "",
  };
}

const wrongOf = ({ sum, shows, makes }: Wrong): string => `${sum} makes ${makes}, not ${shows}`;

function wrongUntrue(place: Place, w: Wrong): Untrue {
  const [at, seen] = [where({ place, at: w.at, text: w.sum }), wrongOf(w)];
  return { key: `sum printed ${place.id} ${w.sum} ${w.shows}`, at, seen, fix: GIVEN, rank: 1, line: `${at}: ${seen}. ${GIVEN}.` };
}

/** Each printed sum that does not work out in a place the work wrote or changed, and that it did not hold before. */
export function wrongWritten(before: readonly Place[], after: readonly Place[]): Untrue[] {
  const had = new Map(before.map((p) => [p.id, p.text]));
  return after.flatMap((p) => {
    const was = had.get(p.id);
    if (was === p.text || p.computed === true) return [];
    const old = new Set(wrongSumsIn(was ?? "").map(wrongOf));
    return wrongSumsIn(p.text).flatMap((w) => (old.has(wrongOf(w)) ? [] : [wrongUntrue(p, w)]));
  });
}

/** What a file with no older one says in figures that contradict one another: its printed sums, and a measure beside the same in another unit. */
export const wrongInNew = (all: readonly Place[]): Untrue[] => [...wrongWritten([], all), ...misconvertedIn([], all).map(misconvertedUntrue)];

/** Each sum that a changed line gives no result of any more. */
function unanswered(before: readonly Place[], after: readonly Place[]): Untrue[] {
  const had = new Map(before.map((p) => [p.id, p.text]));
  return after.flatMap((p) => {
    const was = had.get(p.id);
    if (was === undefined || was === p.text || p.computed === true) return [];
    return resultsLost(was, p.text).map((l): Untrue => {
      const at = where({ place: p, at: l.at, text: l.sum });
      const seen = `"${l.sum}" stands there without its result, which the line gave before: "${l.was}"`;
      const fix = "Write its result after it again, worked out from the figures there now";
      return { key: `result gone ${p.id} ${l.sum}`, at, seen, fix, rank: 1, line: `${at}: ${seen}. ${fix}.` };
    });
  });
}

function underUntrue({ total, rows }: Under): Untrue {
  const [first] = rows;
  const [one, at] = [rows.length === 1, first === undefined ? total.at : where({ place: first, at: 0, text: first.text })];
  const [seen, fix] = [
    `${one ? "the new row stands" : `${rows.length} new rows stand`} under the total "${snippet(total.text, 0, 0)}", which does not count ${one ? "it" : "them"}`,
    `Put ${one ? "it" : "them"} above the total and have it count ${one ? "it" : "them"}, or say in your reply why ${one ? "it stands" : "they stand"} under it`,
  ];
  return { key: `sum passed ${rows.map((r) => r.text).join(" ")}`, at, seen, fix, rank: 1, line: `${at}: ${seen}. ${fix}.` };
}

/** Sums one line names of a file just opened. */
const OPENED = 3;
/** The line of an open on the sums the file prints that do not work out; null for none. */
export function wrongSumsLine(places: readonly Place[]): string | null {
  const all = places.flatMap((place) => wrongSumsIn(place.text, place.flat).map((w) => `${where({ place, at: w.at, text: w.sum })}: ${wrongOf(w)}`));
  const more = all.length - OPENED;
  if (all.length === 0) return null;
  const named = [...all.slice(0, OPENED), ...(more > 0 ? [`${more} more`] : [])].join("; ");
  return `${all.length === 1 ? "A sum the file prints does" : `${all.length} sums the file prints do`} not work out: ${named}. Put right what the request covers, and what goes on from it; name the rest in your reply.`;
}

/** The places of a file before the work and after it. */
export interface Both {
  readonly before: readonly Place[];
  readonly after: readonly Place[];
}

/**
 * What the changes from `before` to `after` left untrue in a file. `today`: YYYY-MM-DD; `rows`: its tables' whole rows,
 * where the places give a table's cells one by one; `last`: the places before the last of the changes, a save, whose
 * numbers the references typed in an earlier one name; `told`: the places another check says the old word of already,
 * as their `at`; `names`: what the file is called.
 */
export function untrueIn(
  { before, after, rows = { before, after }, last = before, told, names }: Both & {
    readonly rows?: Both;
    readonly last?: readonly Place[];
    readonly told?: ReadonlySet<string>;
    readonly names?: FileNames | undefined;
  },
  unseen: () => readonly Place[],
  today: string,
): Untrue[] {
  const changes = changesOf(before, after);
  const misnamed = names === undefined ? null : misnamedIn(before, after, names);
  // Of a workbook the whole rows: its places are the cells that held words before.
  const standIns = names !== undefined && toFillIn(names.now) ? [] : standInsIn(rows.before, rows.after);
  const { over = [], open = [] } = Object.groupBy(standIns, (s) => (openIn(s) === "" ? "over" : "open"));
  const standing = standingIn(before, after, changes, unseen).flatMap((s): Standing[] => {
    const left = s.left.filter((l) => told?.has(l.place.at) !== true);
    return left.length === 0 ? [] : [{ ...s, left }];
  });
  // A save's receipt names each old figure that still stands, a check the long ones and those that words quote.
  const [byReceipt, byCheck] = [standing, standing.filter((s) => isLong(s) || s.quoted === true)].map(
    (all) => new Set(all.flatMap((s) => s.left.map((l) => `${l.place.id} ${digitsOf(s.was)}`))),
  );
  // A sheet's rows, each table of it by itself.
  const blocks = rows.before === before ? rows : { before: blocksOf(before, rows.before), after: blocksOf(after, rows.after) };
  const quotes = citedIn(before, after, rows);
  const halves = halfMoved(before, after, blocks).filter((h) => !quotes.some((c) => c.place.id === h.place.id && c.at === h.at));
  const cited = [...quotes, ...halves].flatMap((c): Untrue[] => {
    const id = `${c.place.id} ${digitsOf(c.shows)}`;
    return byCheck?.has(id) === true ? [] : [{ ...citedUntrue(c), ...(byReceipt?.has(id) === true ? { line: "" } : {}) }];
  });
  const of = [...toldOfRows(before, after, blocks), ...underOldHead(before, after, blocks)].flatMap((c): Untrue[] => {
    const id = `${c.place.id} ${digitsOf(c.shows)}`;
    return byCheck?.has(id) === true ? [] : [{ ...toldUntrue(c), ...(byReceipt?.has(id) === true ? { line: "" } : {}) }];
  });
  const byRank = outrankedIn(before, after);
  const ranked = [...byRank, ...outrankedByFigure(before, after, blocks).filter((r) => !byRank.some((o) => o.place.id === r.place.id))];
  const untimed = [...untimedIn(rows.before, rows.after), ...undaysIn(rows.before, rows.after)];
  const timed = new Set(untimed.flatMap((u) => u.parts.map((p) => p.place.id)));
  const columns = (rows.before === before ? columnsOff(before, after) : columnsOff(blocks.before, blocks.after)).filter((u) => !timed.has(u.place.id));
  // A sentence that two readings find at fault is told once: by the figure that others make, unless that is the new one.
  const sameSentence = (a: { readonly place: Place; readonly at: number }, b: { readonly place: Place; readonly at: number }): boolean => a.place.id === b.place.id && a.place.cells === undefined && sentenceAt(a.place.text, a.at) === sentenceAt(b.place.text, b.at);
  const own = unsaidIn(before, after);
  const olds = new Map(before.map((p) => [p.id, p.text]));
  const unmade = unmadeIn(before, after).filter((u) => olds.get(u.place.id)?.includes(u.shows) !== false || !own.some((o) => sameSentence(o, u)));
  const isTold = (o: { readonly place: Place; readonly at: number }): boolean => unmade.some((u) => sameSentence(u, o));
  const unsaid = own.filter((o) => !isTold(o));
  // Lines of a label and a figure each add up as a table's rows do; a workbook has them in its cells.
  const typed = rows.before === before ? lineRows(before) : [];
  const lines = { before: typed, after: typed.length === 0 ? [] : sameRuns(typed, lineRows(after)) };
  const bare = [...unsummedIn(rows.before, rows.after), ...unsummedIn(lines.before, lines.after)];
  const measured = [...measuredUnsummed(rows.before, rows.after), ...measuredUnsummed(lines.before, lines.after)].filter((m) => !bare.some((u) => u.place.id === m.place.id && u.column === m.column));
  const [unsummed, unleft] = [[...bare, ...measured], [...unleftIn(rows.before, rows.after), ...unleftIn(lines.before, lines.after)]];
  // A row whose total or rest is named as a table's own.
  const reckoned = new Set([...unsummed, ...unleft].map((u) => u.place.id));
  return [
    ...wrongWritten(before, after),
    ...unanswered(before, after),
    ...madeAnew([...unmade, ...(rows.before === before ? [] : unmadeIn(rows.before, rows.after))], unkeptIn(rows.before, rows.after)),
    ...unsaid.map(unsaidUntrue),
    ...unsaidAcross(before, after, rows).filter((u) => !isTold(u) && !unsaid.some((o) => o.place.id === u.place.id && sentenceAt(o.place.text, o.at) === sentenceAt(u.place.text, u.at)) && !reckoned.has(u.place.id)).map(unsaidUntrue),
    ...apartUntrue(namedApartIn(rows.before, rows.after)),
    ...ofLettersIn(before, after).map(letterUntrue),
    ...worksAstray(before, after).map(workUntrue),
    ...unmarkedIn(before, after).map(unsaidUntrue),
    ...unscaledIn(before, after).map(scaleUntrue),
    ...tonguesApart(before, after, rows).map(tonguesUntrue),
    ...(rows.before === before ? tiesBroken(before, after) : []).filter((t) => !cited.some((c) => c.at.startsWith(t.place.at)) && byCheck?.has(`${t.place.id} ${digitsOf(t.shows)}`) !== true).map(tieUntrue),
    ...[...unstatIn(rows.before, rows.after), ...unstatIn(lines.before, lines.after)].map(unsaidUntrue),
    ...unnamedIn(before, after).map(unnamedUntrue),
    ...termsUntrue(termsAmiss(before, after)),
    ...leavesIn(before, after).filter((l) => !unsaid.some((u) => u.place.id === l.place.id)).map(leavesUntrue),
    ...[unkeyedIn(before, after)].flatMap((k) => (k === null ? [] : [keyUntrue(k)])),
    ...outOfReach(before, after, rows).map(reachUntrue),
    ...misconvertedIn(before, after).filter((m) => !unsaid.some((u) => sameSentence(u, m))).map(misconvertedUntrue),
    ...wrongWays(before, after, blocks).map(wayUntrue),
    ...turnedUntrue(turnedDown(before, after)),
    ...misCited(before, after).map(citesUntrue),
    ...(rows.before === before ? minutesOff(before, after) : []).map(minuteUntrue),
    ...cited,
    ...of,
    ...unsummed.map((u) => sumUntrue(u, { before, after })),
    ...underTotals(rows.before, rows.after).map(underUntrue),
    ...unleft.map(leftUntrue),
    ...unsharedIn(rows.before, rows.after, changes).map(unsharedUntrue),
    ...untimed.map(untimedUntrue),
    ...columns.map(columnUntrue),
    ...outOfTimeIn(before, after).map(outOfTimeUntrue),
    ...undrawnIn(before, after).map(undrawnUntrue),
    ...together(standing).map(standingUntrue),
    ...astrayUntrue([
      ...astrayIn(before, after),
      ...(last === before ? [] : astrayIn(last, after, new Set(before.map((p) => p.id)))),
    ]),
    ...[...miscountedIn(before, after), ...(rows.before === before ? [] : miscountedIn(blocks.before, blocks.after))].map(miscountedUntrue),
    ...ranked.map(outrankedUntrue),
    ...offAgenda(before, after).map(agendaUntrue),
    ...behindIn(before, after, changes, today).map(behindUntrue),
    ...(misnamed === null ? [] : [misnamedUntrue(misnamed)]),
    ...[names === undefined ? null : versionsApart(before, after)].flatMap((v) => (v === null ? [] : [versionsUntrue(v)])),
    ...(over.length === 0 ? [] : [leftOver(over)]),
    ...(open.length === 0 ? [] : [openStill(open)]),
    ...[...Map.groupBy(promptsLeft(rows.before, rows.after), (s) => s.text).values()].map(promptUntrue),
    ...(names !== undefined && toFillIn(names.now) ? [] : [...Map.groupBy(guidanceLeft(before, after), (s) => s.text).values()].map(guidanceUntrue)),
  ];
}

/** The receipt's lines: the first of them, and how many more there are. */
export function untrueLines(found: readonly Untrue[]): string[] {
  const all = found.filter((u) => u.line !== "");
  const said = all.filter((u, k) => k < SAID || u.always === true);
  const more = all.length - said.length;
  const rest = `${plural(more, "more thing")} this save left untrue: put these right and save, and the next receipt names ${more === 1 ? "it" : "them"}.`;
  return [...said.map((u) => u.line), ...(more > 0 ? [rest] : [])];
}
