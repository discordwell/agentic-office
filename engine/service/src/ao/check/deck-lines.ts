// What of a box, a table or notes that a deck has no more is gone: the lines of it that stand nowhere in the deck now.
// Slides merged into one keep every line in a box or in notes of another make. A line stands where it lost its bullet, a
// capital, a stop or its spacing, was joined with another, or was put in other words that keep most of its own.
import { titleText } from "../../core/deck-refs/app-props.ts";
import type { DeckModel, PieceModel, SlideModel } from "../../core/pml/index.ts";
import { bodyLines, bodyWords, every, slideLines, slideName } from "./deck-things.ts";
import { leadsIn, namesOf } from "./next-words.ts";
import type { Pairs } from "./pairs.ts";
import type { Thing } from "./things.ts";

/** The share of a line's own words that another holds, from which on it is that line, worded anew. */
const KEPT = 0.6;
/** A line of fewer words of its own than this says too little to be missed alone. */
const TELLING = 2;
/** The share of a line's words and figures that stand anywhere in the deck, from which on the deck tells it still. */
const TOLD = 0.5;
const STEM = 5;
/** A table that lost this share of its cells is gone, though some of its words stand elsewhere. */
const TABLE_GONE = 0.6;

const wordsIn = (t: string): string[] => t.normalize("NFKC").toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];
/** Scripts that part no words by spaces. */
const UNSPACED = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Thai}\p{Script=Lao}\p{Script=Khmer}\p{Script=Myanmar}]/u;
/** The words a line is known by: no figures, which an edit changes, and none of the small ones every line has. */
const ownWords = (t: string): Set<string> => new Set(wordsIn(t).filter((w) => /^\p{L}{4,}$/u.test(w) || UNSPACED.test(w)));

/** Whether a line's words stand in these lines as they are, in one or joined with others. */
function wholeIn(lines: readonly string[]): (line: string) => boolean {
  const all = ` ${lines.flatMap(wordsIn).join(" ")} `;
  const close = all.replaceAll(" ", "");
  return (line) => {
    const words = wordsIn(line);
    return words.length === 0 || all.includes(` ${words.join(" ")} `) || (UNSPACED.test(line) && close.includes(words.join("")));
  };
}

const notesOf = (s: SlideModel): string[] => bodyLines(s.notes?.body ?? null);

/** Whether a line stands among these, as it is or in other words. */
function standsIn(lines: readonly string[]): (line: string) => boolean {
  const whole = wholeIn(lines);
  const held = lines.map(ownWords);
  return (line) => {
    if (whole(line)) return true;
    const own = [...ownWords(line)];
    return own.length > 0 && held.some((h) => own.filter((w) => h.has(w)).length >= own.length * KEPT);
  };
}

const telling = (line: string): boolean => ownWords(line).size >= TELLING;
/** The words and figures of a line, each by its beginning, which its other forms share. */
const stems = (t: string): string[] => [...ownWords(t), ...(t.match(/\p{N}+/gu) ?? [])].map((w) => w.slice(0, STEM));

/**
 * Whether a line alone is worth a word: it says something of its own, and most of that is nowhere in the deck. Where
 * its words stand on several slides it was told in another way.
 */
function missedIn(now: DeckModel): (line: string) => boolean {
  const lines = now.slides.flatMap(slideLines);
  const [is, all] = [standsIn(lines), new Set(lines.flatMap(stems))];
  return (line) => {
    const own = [...new Set(stems(line))];
    return telling(line) && !is(line) && own.filter((w) => all.has(w)).length < own.length * TOLD;
  };
}

const OF_NOTES = "of the speaker notes";
const IN: Readonly<Partial<Record<Thing["kind"], string>>> = { "speaker notes": OF_NOTES, table: "of the table" };

/** How much of a title a sentence names, from which on it leads into that slide. */
const LEADS = 0.5;
/**
 * Whether notes did no more than lead into the slide that came next, "Next is fire and smoke", where another comes next
 * now: they had to go.
 */
export function ledOn(was: DeckModel, now: DeckModel, to: ReadonlyMap<SlideModel, SlideModel>): (t: Thing, s: SlideModel | undefined) => boolean {
  const after = (d: DeckModel, s: SlideModel | undefined): SlideModel | undefined => (s === undefined ? undefined : d.slides.slice(d.slides.indexOf(s) + 1).find((x) => !x.hidden));
  return (t, s) => {
    const next = after(was, s);
    if (t.kind !== "speaker notes" || s === undefined || next === undefined) return false;
    const stands = to.get(next);
    if (stands !== undefined && after(now, to.get(s)) === stands) return false;
    const lines = t.lines ?? [];
    return lines.length > 0 && lines.every((l) => leadsIn([l]).join(" ") === l.trim() && namesOf(l, titleText(next) ?? "") >= LEADS);
  };
}

/** The share of a table's rows of figures that stand nowhere, from which on it is gone. */
const ROWS_GONE = 0.5;
/** Whether a table's rows of figures are told no more: most of them, as "April", "12" and "7", stand together on fewer slides than they did, and in no line and no table's row. */
function rowsMissed(was: DeckModel, now: DeckModel): (t: Thing) => boolean {
  const slidesOf = (d: DeckModel): ((r: readonly string[]) => number) => {
    const slides = d.slides.map((s) => wholeIn(slideLines(s)));
    return (r) => slides.filter((has) => r.every(has)).length;
  };
  const rowsOf = (s: SlideModel): string[] => every(s.pieces).flatMap((p) => (p.table?.rows ?? []).map((r) => r.cells.map((c) => bodyWords(c.text)).join(" ")));
  const [had, has, lines] = [slidesOf(was), slidesOf(now), now.slides.flatMap((s) => [...slideLines(s), ...rowsOf(s)]).map((l) => wholeIn([l]))];
  return ({ rows = [] }) => {
    const figured = rows.filter((r) => r.length > 1 && r.some((c) => /\d/u.test(c)));
    return figured.length > 1 && figured.filter((r) => has(r) < had(r) && !lines.some((holds) => r.every(holds))).length > figured.length * ROWS_GONE;
  };
}

/** How often a line of these words stands in the deck. */
function countOf(deck: DeckModel): (line: string) => number {
  const wordsOf = (line: string): string => wordsIn(line).join(" ");
  const counts = Map.groupBy(deck.slides.flatMap(slideLines), wordsOf);
  return (line) => counts.get(wordsOf(line))?.length ?? 0;
}

/** Places nearer than this, 0.1 in, are one. */
const NEAR = 91_440;
const holds = (p: PieceModel): boolean => p.table !== null || bodyWords(p.text) !== "";
const samePiece = (a: PieceModel, b: PieceModel): boolean =>
  (a.table === null) === (b.table === null) && (a.name === b.name || a.fileId === b.fileId || (Math.abs(a.box.x - b.box.x) < NEAR && Math.abs(a.box.y - b.box.y) < NEAR));

/** Whether a box, a table or notes stand on their slide with words in them still: whatever they say now is an edit. */
export function editedOn(was: SlideModel | undefined, now: SlideModel | undefined): (t: Thing) => boolean {
  if (was === undefined || now === undefined) return () => false;
  const stand = every(now.pieces).filter(holds);
  return (t) => {
    if (t.kind === "speaker notes") return bodyWords(now.notes?.body ?? null) !== "";
    const own = every(was.pieces).filter((p) => (t.kind === "table" ? p.table !== null : p.table === null && bodyWords(p.text) === t.words));
    return own.some((p) => stand.some((q) => samePiece(p, q)));
  };
}

/**
 * What is gone of a thing the deck has no more: nothing where all its lines stand, of notes in other notes, the thing
 * itself where none does, else each line that does not, but of one that was `edited`. Lines that say too little to be
 * told apart, as "Yes" or "6.8%", stand where the deck has as many of them as it had. Notes that stand `at` the slide
 * and that no slide had are the old ones written anew, also where they say what another slide's said, as "Next is …".
 */
export function goneOf(was: DeckModel, now: DeckModel): (t: Thing, edited: (t: Thing) => boolean, at: SlideModel | undefined) => readonly Thing[] {
  const [anywhere, inNotes, missed] = [standsIn(now.slides.flatMap(slideLines)), standsIn(now.slides.flatMap(notesOf)), missedIn(now)];
  const [had, has, untold] = [countOf(was), countOf(now), rowsMissed(was, now)];
  const notesIn = (s: SlideModel | undefined): string => bodyWords(s?.notes?.body ?? null);
  const old = new Set(["", ...was.slides.map(notesIn)]);
  return (t, edited, at) => {
    const { lines, rows: _rows, ...rest } = t;
    if (lines === undefined) return [t];
    if (!lines.some(telling)) return lines.length > 0 && lines.every((l) => has(l) >= had(l)) ? [] : [t];
    const is = t.kind === "speaker notes" ? inNotes : anywhere;
    const gone = lines.filter((l) => !is(l));
    if (gone.length === lines.length || (t.kind === "table" && gone.length >= lines.length * TABLE_GONE)) return t.kind === "speaker notes" && !old.has(notesIn(at)) ? [] : [t];
    if (edited(t)) return [];
    if (untold(t)) return [t];
    return gone.filter(missed).map((line) => ({ ...rest, kind: "line", same: line, words: line, place: IN[t.kind] ?? "" }));
  };
}

/** The share of a slide's lines that stand on one new slide, from which on it was put into that one, and the fewest. */
const MERGED = 0.6;
const LINES = 2;
/** Past this many of its lines gone, they were cut on purpose. */
const DROPPED = 3;

const FOOT: ReadonlySet<string> = new Set(["dt", "ftr", "sldNum"]);
/** A slide's lines but its title's, which a slide put into another gives up, and its foot's, which every slide has. */
const ownLines = (s: SlideModel): string[] => {
  const title = new Set((titleText(s) ?? "").split("↵").map((l) => l.trim()));
  return slideLines({ ...s, pieces: s.pieces.filter((p) => !FOOT.has(p.placeholder?.type ?? "")) }).filter((l) => !title.has(l));
};

/** The new slide that holds the most of an old one's lines; none that holds enough of them. */
function takenInto(s: SlideModel, holding: readonly (readonly [SlideModel, (line: string) => boolean])[]): SlideModel | null {
  const lines = ownLines(s);
  const [most] = holding.map(([n, has]) => [n, lines.filter(has).length] as const).toSorted((a, b) => b[1] - a[1]);
  return most === undefined || lines.length < LINES || most[1] < lines.length * MERGED ? null : most[0];
}

/**
 * The lines that stand nowhere, of slides that are gone and whose other lines stand on a new one that is another old
 * slide's too. A slide that alone became one, or gave it its title, was edited; and where another went with all it held,
 * the deck was cut down, and lines with it.
 */
export function droppedInMerging(was: DeckModel, now: DeckModel, { to, cut }: Pairs<SlideModel>): Thing[] {
  if (cut.size === 0) return [];
  const holding = now.slides.map((n) => [n, wholeIn(slideLines(n))] as const);
  const into = new Map([...cut].map((s) => [s, takenInto(s, holding)] as const));
  if ([...into.values()].includes(null)) return [];
  const homes = Map.groupBy([...to.values(), ...into.values()], (n) => n);
  const missed = missedIn(now);
  return [...into].flatMap(([s, n]) => {
    if (n === null || (homes.get(n)?.length ?? 0) < 2 || titleText(s) === titleText(n)) return [];
    const notes = new Set(notesOf(s));
    const gone = ownLines(s).filter(missed);
    if (gone.length > DROPPED) return [];
    return gone.map((line): Thing => ({ kind: "line", home: slideName(was, s), same: line, words: line, place: notes.has(line) ? OF_NOTES : "", beside: [] }));
  });
}
