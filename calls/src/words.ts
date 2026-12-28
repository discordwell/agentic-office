// An edit by words: the one place of a file where they stand, and the text of its line with others there. They are sought
// as a reader sees them, through bold and links, a field by what it shows, straight quotes for curly ones. What `find`
// and `text` both say stays as the file has it; only what differs between the two is written, in the look of what it
// replaces.
import type { InlineToken } from "@agentic-office/contracts";
import { closestMiss, foldMap, sourceSpanOf } from "@agentic-office/contracts/fold";
import {
  BOX_OFF,
  BOX_ON,
  boxState,
  equationForm,
  faceWords,
  formText,
  isForm,
  LABEL_HEAD,
  linkedForm,
  linkedWords,
  parseInline,
  renderMarked,
  tokensMatchText,
  withFormText,
  wordsAlone,
} from "@agentic-office/contracts/marks";
import { longerQuote, tokenize } from "@agentic-office/service/core";
import { stretchesOf, type Stretch } from "@agentic-office/service/folder";
import type { Laid, Layout } from "./layout.ts";
import type { FindEdit, LineBase, Part, Refusal } from "./types.ts";

type Leaf = Exclude<InlineToken, { t: "link" }>;
/** A stretch of words in one look, a tab, a line break or an object, and where the link it is in leads. */
export interface Piece {
  readonly own: Leaf;
  readonly link: string | null;
}
interface Span {
  readonly from: number;
  readonly to: number;
}
/**
 * Where one paragraph stands in a line's text. Of a deck: "deck" has no looks in braces after words, `[x]{red}`, and "bare"
 * no signs of the notation at all, as a chart's names.
 */
export interface Stands extends Stretch {
  readonly signs?: "deck" | "bare";
}
/** One paragraph of a line: its place in the line's text, and its words as a reader sees them. */
export interface Passage<L extends LineBase = Laid> {
  readonly line: L;
  readonly stretch: Stands;
  readonly shown: string;
}
/** Words found, by their offsets in what the passage shows. `named`: with each object as its token. */
export interface Hit<L extends LineBase = Laid> extends Span {
  readonly passage: Passage<L>;
  readonly named: boolean;
  /** Of a mark in brackets: where its name begins, whose look the words in its place take. */
  readonly nameAt?: number;
}
/** New words for a span of what a passage shows. */
interface Region extends Span {
  readonly news: readonly Piece[];
  /** They look as they are given; else a word given in no look takes that of the words it replaces. */
  readonly asGiven: boolean;
  /** Where the word stands whose look they take, where that is not the first one replaced. */
  readonly like?: number;
}
/** What an edit by words makes of its line. */
export interface Replaced<L extends LineBase = Laid> {
  readonly edit: number;
  readonly hit: Hit<L>;
  readonly regions: readonly Region[];
  /** It is one of several that the edit finds by itself: where another edit takes the line out, nothing is asked of it. */
  readonly passes?: true;
}
type Why = Omit<Refusal, "edit">;

/** So much of a text is quoted in a refusal, and so many lines are named. */
const NAMED = 90;
const FEW = 3;
const LETTER = /[\p{L}\p{N}\p{M}]/u;
const WORDS = /[\p{L}\p{N}\p{M}]+/gu;
/** Scripts that put no space between words: there a letter before or after is no part of the same word. */
const UNSPACED = /[\p{scx=Han}\p{scx=Hiragana}\p{scx=Katakana}\p{scx=Hangul}\p{scx=Thai}\p{scx=Lao}\p{scx=Khmer}\p{scx=Myanmar}]/u;
/** Signs of the notation; words that have none are what they show. */
const MARKUP = /[\\*~[<⟦⍽¶{]/u;
const FIELD = /^⟦field [^:⟧]*: "(.*)"⟧$/su;
const PARTS: ReadonlySet<string> = new Set<Part>(["body", "header", "footer", "footnotes", "endnotes"]);

const flat = (tokens: readonly InlineToken[], link: string | null = null): Piece[] =>
  tokens.flatMap((t) => (t.t === "link" ? flat(t.children, t.target) : [{ own: t, link }]));
const asIs = (text: string): Piece => ({ own: { t: "text", text, marks: [] }, link: null });
/** Words in the notation of the lines they stand in. */
const read = (text: string, signs: Stands["signs"]): Piece[] => (signs === "bare" ? [asIs(text)] : flat(parseInline(text, signs === undefined).tokens));
const piecesIn = (text: string, { boxed, signs }: Stands): Piece[] =>
  boxed !== true
    ? read(text, signs)
    : linkedWords(text).map((x) => ({ own: { t: "text", text: x.words, marks: [] }, link: x.target }));
export const piecesOf = ({ line, stretch }: Omit<Passage<LineBase>, "shown">): Piece[] => piecesIn(line.text.slice(stretch.from, stretch.to), stretch);
/** What a reader sees of a piece: of an object a form's words or a field's result, else nothing. */
export const seenOf = ({ own }: Piece, named = false): string => {
  if (own.t !== "atom" || named) return tokensMatchText([own]);
  return isForm(own.token) ? formText(own.token) : (FIELD.exec(own.token)?.[1] ?? "");
};
const shownBy = (pieces: readonly Piece[], named = false): string => pieces.map((p) => seenOf(p, named)).join("");
/** What a reader sees of a stretch of a line's text, a tab as ⇥ and a line break as ↵. */
export function shownIn(line: string, stretch: Stands, seen: (p: Piece) => string = seenOf): string {
  const text = line.slice(stretch.from, stretch.to);
  return MARKUP.test(text) ? piecesIn(text, stretch).map((p) => seen(p)).join("") : text;
}

/** What the [ ] of a header's or a footer's first line starts with, and what a note's first line does. */
const PLACED = /^\[sections? \d[^\]]*? · [^\]·]*(?:header|footer)\b/u;
const NOTED = /^(?:\[[^\]^][^\]]*\] )?\[\^e?\w+\]: /u;
/** What parts a cell from the next one: any other thing between two paragraphs is within one cell or text box. */
const NEXT_CELL = /^(?:"⟧)? \|(?: |$)/u;

const BLOCK_CONTROL = /^⟦block content control: "(.*)" · kept as is⟧$/su;
/** Also what no edit by words finds: a tick, an equation, and the paragraphs of a control that is kept as it is. */
export function readOf(p: Piece): string {
  if (p.own.t !== "atom") return seenOf(p);
  const { token } = p.own;
  const ticked = boxState(token);
  if (ticked !== null) return ticked ? BOX_ON : BOX_OFF;
  const held = BLOCK_CONTROL.exec(token)?.[1];
  return held === undefined ? (equationForm(token) ?? seenOf(p)) : wordsAlone(held).replaceAll('" · "', "\n");
}

/**
 * The words of a line of `read` as a reader sees them, and so what was given to `plain`: without the line's looks, its
 * marker and number, bold and the other marks, and backslashes. A field, a control and a link are the words they show; a
 * picture, a note's sign, a table's own line and a section's end have none. A tab and a line break are "\t" and "\n", as
 * are what parts two cells and what parts two paragraphs in one.
 */
export function words(text: string): string {
  const all = stretchesOf(text, PLACED.test(text) ? "header" : NOTED.test(text) ? "footnotes" : "body");
  const seen = all.map((stretch, i) => {
    const before = all[i - 1];
    const parted = before === undefined ? "" : NEXT_CELL.test(text.slice(before.to)) ? "\t" : "\n";
    return `${parted}${shownIn(text, stretch, readOf)}`;
  });
  return seen.join("").replaceAll("⇥", "\t").replaceAll("↵", "\n");
}

const PASSAGES = new WeakMap<Laid, readonly Passage[]>();
/** The stretches of a line between which no match runs: the very same ones each time, as places are told apart by them. */
export function passagesIn(line: Laid): readonly Passage[] {
  const had = PASSAGES.get(line);
  if (had !== undefined) return had;
  const all = stretchesOf(line.text, line.part).map((stretch): Passage => ({ line, stretch, shown: shownIn(line.text, stretch) }));
  PASSAGES.set(line, all);
  return all;
}
export const passagesOf = ({ lines }: Layout): readonly Passage[] => lines.flatMap(passagesIn);

/** Where `sought`, folded, stands in a text, and whether as whole words. */
function standsIn(text: string, sought: string): (Span & { readonly whole: boolean })[] {
  if (/^[ -~]*$/u.test(text) && !text.includes(sought)) return [];
  // A tab can stand in the words themselves, where ⇥ is one that Word sets.
  const map = foldMap(text.replaceAll("\t", "⇥"));
  const out: (Span & { readonly whole: boolean })[] = [];
  const between = (a: number): readonly [string, string] => [map.folded[a - 1] ?? "", map.folded[a] ?? ""];
  const inWord = (a: number): boolean => between(a).every((c) => LETTER.test(c) && !UNSPACED.test(c));
  for (let i = map.folded.indexOf(sought); i >= 0; i = map.folded.indexOf(sought, i + 1)) {
    const end = i + sought.length;
    // An accent that stands after its letter is a part of it.
    if (/\p{M}/u.test(between(i)[1]) || /\p{M}/u.test(between(end)[1])) continue;
    out.push({ ...sourceSpanOf(map, text, i, end), whole: !inWord(i) && !inWord(end) });
  }
  return out;
}

/** Every place that shows the words, whole ones where there are any: "rent" is no part of "current" beside itself. */
function hitsOf<L extends LineBase>(passages: readonly Passage<L>[], words: string): Hit<L>[] {
  const sought = foldMap(words).folded;
  if (sought === "") return [];
  // Words that name an object are sought where its token stands, and all others in what a reader sees.
  const named = sought.includes("⟦");
  const hits = passages.flatMap((passage) => {
    const pieces = named ? piecesOf(passage) : [];
    const ends = named ? endsOf(pieces) : null;
    return standsIn(named ? shownBy(pieces, true) : passage.shown, sought).flatMap(({ from, to, whole }) =>
      // A part of a token is no words.
      ends !== null && ![from, to].every((x) => ends(x)) ? [] : [{ whole, hit: { passage, named, from, to } }],
    );
  });
  const whole = hits.filter((h) => h.whole);
  return (whole.length > 0 ? whole : hits).map((h) => h.hit);
}

/** Whether an offset in what the pieces show with their tokens cuts none of these. */
function endsOf(pieces: readonly Piece[]): (at: number) => boolean {
  const inside: Span[] = [];
  let from = 0;
  for (const p of pieces) {
    const to = from + seenOf(p, true).length;
    if (p.own.t === "atom") inside.push({ from, to });
    from = to;
  }
  return (at) => !inside.some((x) => x.from < at && at < x.to);
}

const typed = (words: string): string => words.replace(/\r\n?|[\n\u2028\u2029]/gu, "↵").replaceAll("\t", "⇥");
const quoted = (words: string): string => `"${words.length > NAMED ? `${words.slice(0, NAMED).trimEnd()}…` : words}"`;
const based = ({ line, part, text }: LineBase): LineBase => ({ line, part, text });
const inPart = (part: string | undefined): string => (part === undefined ? "" : ` of the part "${part}"`);

/** Words to find and those that come in their place, as an edit of any format gives them. */
interface Sought {
  readonly find: string;
  readonly text: string;
  readonly part?: string;
}
/** A reading of `find`, with what `text` says beside it. */
interface Asked {
  readonly find: readonly Piece[];
  readonly text: readonly Piece[];
}
/** Where the words of a line of the file's format stand in its text. */
type StretchesOf = (line: string) => readonly Stands[];
/** `find` as a reader sees it, as a line writes it, and as a whole line, whose head `text` then has too. */
function readingsOf({ find, text }: Sought, stretches: StretchesOf): Asked[] {
  const line = typed(find);
  const [only, more] = stretches(line);
  const head = only === undefined || more !== undefined ? "" : line.slice(0, only.from);
  const as = only?.signs;
  return [
    { find: [asIs(line)], text: read(typed(text), as) },
    { find: read(line, as), text: read(typed(text), as) },
    ...(head !== "" && typed(text).startsWith(head) ? [{ find: read(line.slice(head.length), as), text: read(typed(text).slice(head.length), as) }] : []),
  ];
}

/** The words' one place and the reading that has it, or why they have none. */
function placeOf<L extends LineBase>(passages: readonly Passage<L>[], edit: Sought, stretches: StretchesOf): { readonly hit: Hit<L>; readonly asked: Asked } | Why {
  const { find, part } = edit;
  for (const asked of readingsOf(edit, stretches)) {
    const hits = hitsOf(passages, shownBy(asked.find, true));
    const [hit, more] = hits;
    if (hit !== undefined && more === undefined) return { hit, asked };
    if (hit !== undefined) return inPlaces(passages, hits, find, part);
  }
  return notFound(passages, find, part);
}

function inPlaces(passages: readonly Passage<LineBase>[], hits: readonly Hit<LineBase>[], find: string, part: string | undefined): Why {
  const lines = [...new Set(hits.map((h) => h.passage.line))];
  const once = (quote: string): boolean => hitsOf(passages, quote).length === 1;
  const longer = hits.slice(0, FEW).flatMap((hit) => {
    const quote = hit.named ? undefined : longerQuote(hit.passage.shown, hit, once);
    return quote === undefined ? [] : [`"${quote}" in ${hit.passage.line.line}`];
  });
  const more = `Give more of the words round those you mean, as ${[...new Set(longer)].join(", or ")}`;
  // Words that are all of their line, as a column's heading, have none round them.
  const instead = longer.length === 0 ? "Name the line you mean and give its whole text: { line, text }." : longer.length < Math.min(hits.length, FEW) ? `${more}, or name the line and give its whole text: { line, text }.` : `${more}.`;
  const where = lines.length === 1 ? `${hits.length} times in the line ${lines[0]?.line}` : `in ${hits.length} places, in ${lines.length} lines`;
  return { code: "words_in_places", said: `The words ${quoted(find)} stand ${where}${inPart(part)}. ${instead}`, lines: lines.map(based) };
}

/** `some` of a text's words, with the rest of the word at either end. */
function wholeWords(text: string, some: string): string {
  let from = text.indexOf(some);
  let to = from + some.length;
  while (LETTER.test(text[from - 1] ?? "")) from--;
  while (LETTER.test(text[to] ?? "")) to++;
  return text.slice(from, to);
}

/** The lines that hold most of the words sought, side by side as they are there, and what the nearest says in their place. */
function notFound(passages: readonly Passage<LineBase>[], find: string, part: string | undefined): Why {
  const wordsIn = (text: string): string[] => foldMap(text).folded.toLowerCase().match(WORDS) ?? [];
  const pairsIn = (words: readonly string[]): string[] => words.slice(1).map((w, k) => `${words[k]} ${w}`);
  const sought = [...new Set(wordsIn(find))];
  const pairs = [...new Set(pairsIn(wordsIn(find)))];
  const letters = (words: readonly string[]): number => words.reduce((n, w) => n + w.length, 0);
  const near = passages
    .map((passage) => {
      const words = wordsIn(passage.shown);
      const [has, beside] = [new Set(words), new Set(pairsIn(words))];
      const held = letters(sought.filter((w) => has.has(w)));
      return { passage, held, near: held + letters(pairs.filter((w) => beside.has(w))) };
    })
    .filter(({ held }) => held > 0 && held * 3 >= letters(sought))
    .sort((a, b) => b.near - a.near || a.passage.shown.length - b.passage.shown.length)
    .filter((x, _, all) => x.near * 2 >= (all[0]?.near ?? 0))
    .slice(0, FEW);
  const lines = [...new Set(near.map((n) => n.passage.line))];
  const [first] = near;
  const said = `No line${inPart(part)} holds the words ${quoted(find)}.`;
  if (first === undefined) return { code: "words_not_found", said, lines: [] };
  const { shown, line } = first.passage;
  const there = shown.length > NAMED ? wholeWords(shown, closestMiss(shown, find)?.text ?? shown) : shown;
  return { code: "words_not_found", said: `${said} The nearest are in the line ${line.line}: ${quoted(there)}.`, lines: lines.map(based) };
}

/** A word, a sign, a space or an object of what is asked, and the look it is given in, "" for none. */
interface Unit extends Span {
  readonly text: string;
  readonly look: string;
  readonly piece: Piece;
}
const lookOf = ({ own, link }: Piece): string => {
  const [marks, look] = own.t === "text" || own.t === "tab" ? [own.marks ?? [], own.look] : [[], undefined];
  return marks.length === 0 && look === undefined && link === null ? "" : JSON.stringify([marks, look, link]);
};
function unitsOf(pieces: readonly Piece[]): Unit[] {
  let at = 0;
  return pieces.flatMap((piece): Unit[] => {
    const start = at;
    const text = tokensMatchText([piece.own]);
    at += text.length;
    const [look, { own }] = [lookOf(piece), piece];
    if (own.t !== "text") return [{ text, look, piece, from: start, to: at }];
    return tokenize(text).map((t) => {
      const from = start + t.at;
      return { text: t.text, look, piece: { ...piece, own: { ...own, text: t.text } }, from, to: from + t.text.length };
    });
  });
}

/** Above this many pairs of units the words between those that both start and end with are replaced whole. */
const MOST = 250_000;

/** The units that `was` and `now` have in common, in order: the most words, then signs, then spaces. */
function common(was: readonly Unit[], now: readonly Unit[]): (readonly [number, number])[] {
  const same = (i: number, j: number): boolean => was[i]?.text === now[j]?.text && was[i]?.look === now[j]?.look;
  let head = 0;
  while (head < Math.min(was.length, now.length) && same(head, head)) head++;
  let tail = 0;
  while (tail < Math.min(was.length, now.length) - head && same(was.length - 1 - tail, now.length - 1 - tail)) tail++;
  const [n, m] = [was.length - head - tail, now.length - head - tail];
  const between: (readonly [number, number])[] = [];
  if (n * m <= MOST) {
    const worth = (text: string): number => (LETTER.test(text) ? 10_000 : /\S/u.test(text) ? 100 : 1);
    const table = Array.from({ length: n + 1 }, () => new Float64Array(m + 1));
    const at = (i: number, j: number): number => table[i]?.[j] ?? 0;
    for (let i = n - 1; i >= 0; i--)
      for (let j = m - 1; j >= 0; j--) {
        const kept = same(head + i, head + j) ? at(i + 1, j + 1) + worth(was[head + i]?.text ?? "") : 0;
        (table[i] as Float64Array)[j] = Math.max(kept, at(i + 1, j), at(i, j + 1));
      }
    for (let [i, j] = [0, 0]; i < n && j < m;) {
      if (at(i, j) === at(i + 1, j)) i++;
      else if (at(i, j) === at(i, j + 1)) j++;
      else between.push([head + i++, head + j++]);
    }
  }
  return [
    ...Array.from({ length: head }, (_, k) => [k, k] as const),
    ...between,
    ...Array.from({ length: tail }, (_, k) => [was.length - tail + k, now.length - tail + k] as const),
  ];
}

/** What of the words found gives way to what, by offsets in what the passage shows. */
function regionsOf({ find, text }: Asked, hit: Hit<LineBase>, shown: string): Region[] {
  const was = unitsOf(find);
  // Where `find` gives a look, `text` says the look of every word.
  const asGiven = was.some((u) => u.look !== "");
  const now = unitsOf(text);
  const there = shown.slice(hit.from, hit.to);
  const [given, own] = [foldMap(shownBy(find, true)), foldMap(there)];
  const folded = (at: number): number => {
    const k = given.source.findIndex((x) => x >= at);
    return k < 0 ? given.folded.length : k;
  };
  const out: Region[] = [];
  let [i, j] = [0, 0];
  for (const [x, y] of [...common(was, now), [was.length, now.length] as const]) {
    if (x > i || y > j) {
      const [from, to] = [folded(was[i]?.from ?? Number.POSITIVE_INFINITY), folded(was[x]?.from ?? Number.POSITIVE_INFINITY)];
      const span = sourceSpanOf(own, there, from, to);
      out.push({ from: hit.from + span.from, to: hit.from + span.to, news: now.slice(j, y).map((u) => u.piece), asGiven });
    }
    [i, j] = [x + 1, y + 1];
  }
  return out;
}

/** The edit's words found and the new ones in their place, or why it cannot be made. */
export function replacedBy(layout: Layout, edit: number, asked: FindEdit): Replaced | Why {
  const { part } = asked;
  if (part !== undefined && !PARTS.has(part)) return { code: "part_unknown", said: `A Word file has no part "${part}": it is one of ${[...PARTS].join(", ")}.` };
  return replacedIn(passagesOf(layout).filter((p) => part === undefined || p.line.part === part), edit, asked, (line) => stretchesOf(line, part ?? "body"));
}

/** The same among the passages of a file of any format, whose lines have their words where `stretches` says. */
export function replacedIn<L extends LineBase>(passages: readonly Passage<L>[], edit: number, asked: Sought, stretches: StretchesOf): Replaced<L> | Why {
  const { find, text } = asked;
  if (find.trim() === "") return { code: "text_empty", said: "There are no words to find." };
  if (/[\r\n]/u.test(text.trim()) && !/[\r\n]/u.test(find))
    return { code: "text_unread", said: "The words that others give way to are of one line: name the line and give its text to add lines after it." };
  const place = placeOf(passages, asked, stretches);
  if ("code" in place) return place;
  const { hit } = place;
  const pieces = piecesOf(hit.passage);
  const shown = shownBy(pieces, hit.named);
  const regions = regionsOf(place.asked, hit, shown);
  const held = regions.flatMap((r) => heldBy(pieces, hit, r) ?? [])[0];
  if (held !== undefined) {
    const words = quoted(seenOf(held));
    const said =
      held.own.t === "atom" && isForm(held.own.token)
        ? `a field to fill in holds ${words}, and the words run over its edge: change those in it and those beside it in two edits.`
        : `a field shows ${words}, which Word works out anew: give the line's whole text, { line, text }, with other words in the field's place.`;
    return { code: "words_in_field", said: `In the line ${hit.passage.line.line} ${said}` };
  }
  return { edit, hit, regions };
}

interface Seen extends Span {
  readonly piece: Piece;
}
/** Each piece by the offsets of what it shows. */
function seenIn(pieces: readonly Piece[], named: boolean): Seen[] {
  let at = 0;
  return pieces.map((piece) => {
    const from = at;
    at += seenOf(piece, named).length;
    return { piece, from, to: at };
  });
}

/** The form whose words a region changes, the words found or a part of theirs being all in it; undefined for none. */
const formOf = (seen: readonly Seen[], hit: Hit<LineBase>, { from, to }: Span): Seen | undefined =>
  seen.find(
    ({ piece: { own }, ...x }) =>
      !hit.named && own.t === "atom" && isForm(own.token) && x.from <= from && to <= x.to && (from < to || (x.from < from && to < x.to) || (x.from <= hit.from && hit.to <= x.to)),
  );

/** The field whose words a region would write over, or in; null for none. */
function heldBy(pieces: readonly Piece[], hit: Hit<LineBase>, region: Region): Piece | null {
  const seen = seenIn(pieces, hit.named);
  if (hit.named || formOf(seen, hit, region) !== undefined) return null;
  const { from, to } = region;
  const held = seen.find(({ piece: { own }, ...x }) => own.t === "atom" && x.from < x.to && (from < to ? x.from < to && from < x.to : x.from < from && from < x.to));
  return held?.piece ?? null;
}

/** Other words for all of a stretch that is known, as a mark that somebody typed for a place to fill in, in its look. */
export const filledAt = (edit: number, hit: Hit, words: string): Replaced => ({
  edit,
  hit,
  passes: true,
  regions: [{ from: hit.from, to: hit.to, news: words === "" ? [] : [{ own: { t: "text", text: typed(words), marks: [] }, link: null }], asGiven: false, ...(hit.nameAt === undefined ? {} : { like: hit.nameAt }) }],
});

/** An offset in what a passage shows, for one that counts its objects by their tokens. */
function shownAt({ passage, named }: Hit<LineBase>, at: number): number {
  if (!named) return at;
  let [from, shown] = [0, 0];
  for (const p of piecesOf(passage)) {
    const [own, seen] = [seenOf(p, true).length, seenOf(p).length];
    if (at < from + own) return shown + (p.own.t === "atom" ? 0 : at - from);
    from += own;
    shown += seen;
  }
  return shown;
}

/** Whether two edits by words are of words that overlap. */
export function overlap({ hit: a }: Replaced<LineBase>, { hit: b }: Replaced<LineBase>): boolean {
  if (a.passage !== b.passage) return false;
  if (a.named === b.named) return a.from < b.to && b.from < a.to;
  return shownAt(a, a.from) < shownAt(b, b.to) && shownAt(b, b.from) < shownAt(a, a.to);
}

/** The pieces with a region's new words in its place. */
function put(pieces: readonly Piece[], hit: Hit<LineBase>, region: Region): Piece[] {
  const { from, to, news, asGiven } = region;
  const seen = seenIn(pieces, hit.named);
  const form = formOf(seen, hit, region);
  if (form?.piece.own.t === "atom") {
    const { own } = form.piece;
    const words = formText(own.token);
    const now = `${words.slice(0, from - form.from)}${shownBy(news)}${words.slice(to - form.from)}`;
    return pieces.map((p) => (p === form.piece ? { ...p, own: { ...own, token: withFormText(own.token, now) } } : p));
  }
  const words = seen.filter((x) => x.piece.own.t === "text" && x.from < x.to);
  const like = (words.find((x) => region.like !== undefined && x.from <= region.like && region.like < x.to) ?? words.find((x) => (from < to ? x.from <= from && from < x.to : x.from < from && from <= x.to)) ?? words.find((x) => x.to > from) ?? words.at(-1))?.piece;
  const dressed = ({ own, link }: Piece): Piece => {
    if (own.t !== "text" || like?.own.t !== "text") return { own, link: link ?? like?.link ?? null };
    const look = own.look ?? like.own.look;
    return { own: { ...own, marks: own.marks.length > 0 ? own.marks : like.own.marks, ...(look === undefined ? {} : { look }) }, link: link ?? like.link };
  };
  const cut = (x: Seen, a: number, b: number): Piece[] =>
    b <= a || x.piece.own.t !== "text" ? [] : [{ ...x.piece, own: { ...x.piece.own, text: x.piece.own.text.slice(a - x.from, b - x.from) } }];
  // An object that shows nothing stays, as a note's mark among the words replaced does, after the new ones.
  const [before, kept, after]: [Piece[], Piece[], Piece[]] = [[], [], []];
  for (const x of seen) {
    const inside = x.from >= from && x.to <= to;
    if (x.from === x.to) (x.from <= from ? before : x.from < to ? kept : after).push(x.piece);
    else if (x.to <= from) before.push(x.piece);
    else if (x.from >= to) after.push(x.piece);
    else if (!inside || x.piece.own.t === "text") {
      before.push(...cut(x, x.from, from));
      after.push(...cut(x, to, x.to));
    }
  }
  return [...before, ...(asGiven ? news : news.map(dressed)), ...kept, ...after];
}

/** The pieces as tokens, those of one link in it. */
function joined(pieces: readonly Piece[]): InlineToken[] {
  const out: InlineToken[] = [];
  for (const { own, link } of pieces) {
    const last = out.at(-1);
    if (link === null) out.push(own);
    else if (last?.t === "link" && last.target === link) out[out.length - 1] = { ...last, children: [...last.children, own] };
    else out.push({ t: "link", target: link, children: [own] });
  }
  return out;
}

function written(pieces: readonly Piece[], boxed: boolean): string {
  if (boxed) return linkedForm(joined(pieces).map((t) => (t.t === "link" ? { words: tokensMatchText(t.children), target: t.target } : { words: tokensMatchText([t]), target: null })));
  const words = renderMarked(joined(pieces), [], (look) => (look === undefined ? "" : faceWords(look).join(" · ")));
  // Words that begin with a number are words, and no number of an item.
  return LABEL_HEAD.test(words) ? `\\${words}` : words;
}

/** The line's text with all that these edits, each of other words of it, make of it. `write`: its words in the notation of the file's format. */
export function textWith<L extends LineBase>(line: L, all: readonly Replaced<L>[], write?: (tokens: readonly InlineToken[], stretch: Stands) => string): string {
  let { text } = line;
  const by = [...Map.groupBy(all, (r) => r.hit.passage)].sort(([a], [b]) => b.stretch.from - a.stretch.from);
  for (const [passage, some] of by) {
    // From the last on, so that each stands where it was found; at one place what is added comes before what is replaced.
    const regions = some
      .flatMap(({ hit, regions: own }) => own.map((region) => ({ hit, region, from: shownAt(hit, region.from), to: shownAt(hit, region.to) })))
      .sort((a, b) => b.from - a.from || b.to - a.to || b.hit.from - a.hit.from);
    const pieces = regions.reduce<readonly Piece[]>((now, { hit, region }) => put(now, hit, region), piecesOf(passage));
    text = `${text.slice(0, passage.stretch.from)}${write === undefined ? written(pieces, passage.stretch.boxed === true) : write(joined(pieces), passage.stretch)}${text.slice(passage.stretch.to)}`;
  }
  return text;
}
