// What is said of a Word file's pages in words for a file whatever wrote it: a save's notes name the lines of its folder
// and the words those lines take, which a file changed by a script has none of.
import { listed, type EmptyPage, type Finding } from "@agentic-office/service/ao/check";
import { rowsIn, type BodyLine } from "../page-lines.ts";
import { quoted, type Laid, type PageNote } from "../page-note.ts";
import { newSince, type Placed } from "./since.ts";

/** Words of a line that name it. */
const QUOTED = 6;

/** The line of an anchor that holds words, a table's first such row, by index; -1 for none. */
const lineOf = (lines: readonly BodyLine[], anchor: string): number =>
  lines.findIndex((l) => (l.anchor === anchor || l.row?.table === anchor) && l.draws.words.length > 0);

/** A line's first words, in small letters. */
const firstOf = (l: BodyLine | undefined): string => {
  const words = l?.draws.words ?? [];
  return `"${words.slice(0, QUOTED).join(" ")}${words.length > QUOTED ? " …" : ""}"`;
};
const wordsAt = (lines: readonly BodyLine[], anchor: string): string => firstOf(lines[lineOf(lines, anchor)]);
/** The first words of the line a note is of, "" for a note of a whole page. */
const wordsOf = (n: PageNote, { lines }: Laid): string => /\{([0-9a-z]{6})\}/u.exec(n.key)?.[1]?.replace(/^.*$/u, (a) => wordsAt(lines, a)) ?? "";

/** The same as a page draws them. */
function drawnAt(laid: Laid, anchor: string): string {
  const at = lineOf(laid.lines, anchor);
  const page = laid.placing.of.findIndex((of) => at >= 0 && of.includes(at));
  return page < 0 ? wordsAt(laid.lines, anchor) : quoted(laid, page, at);
}

const plain = (text: string, laid: Laid): string =>
  text
    .replace(/(?<=lines to sign, |end of the letter, )\{([0-9a-z]{6})\}(?=,)/gu, (_, k: string) => drawnAt(laid, k))
    .replace(/(?<=the next heading), \{[0-9a-z]{6}\}( "[^"]*"),/gu, "$1")
    .replace(/(?<="), \{[0-9a-z]{6}\}(?= ")/gu, ",")
    .replace(/, \{[0-9a-z]{6}\}(?= "|(?= ")|,|$)/gu, "")
    .replace(/\{[0-9a-z]{6}\} (?=")/gu, "")
    .replace(/\{([0-9a-z]{6})\}/gu, (_, a: string) => drawnAt(laid, a));

/** The kind of a note, its key less the line it is of. */
const kindOf = (n: PageNote): string => n.key.replace(/ (?:before )?\{.*$/u, "").replace(/ \d+$/u, "");

/** Where a mend names what leads to a table. */
const LEAD = "{lead}";
/** What puts each kind right, as Word and its file name it. */
const FIXES: readonly (readonly [RegExp, string])[] = [
  // Rows kept whole can go over the page and leave the table's first one at its foot.
  [/^row/u, "Keep each row of the table on one page (w:cantSplit), and its first row with the one under it (w:keepNext in its paragraphs)"],
  [/^table split/u, `Set "keep with next" (w:keepNext) on the paragraphs of its rows, but not the last row's, and on ${LEAD}, so that they go along`],
  [/^no header row/u, "Repeat its first row at the top of each page (w:tblHeader)"],
  [/^table start/u, `Repeat its first row at the top of each page (w:tblHeader), and set "keep with next" (w:keepNext) on the paragraphs of that row, and on ${LEAD}, so that they go along`],
  [/^last row/u, 'Set "keep with next" (w:keepNext) on the paragraphs of the row before it, so that two go over, or make room for it on the page before'],
  [/^alone/u, 'Set "keep with next" (w:keepNext) on the paragraph before, so that it goes along, or gain the room on the page before from empty lines and the space between paragraphs'],
  [/^second page/u, "If it should stay one page, gain the room from empty lines, the space between paragraphs or the margins"],
  [/^signing/u, 'Bring them back with less space above them on the page before, or set "keep with next" (w:keepNext) on the lines before them, so that the text over them goes along'],
];

const upper = (t: string): string => t.charAt(0).toUpperCase() + t.slice(1);

/** Lines between a heading and its table, up to which the heading is the table's. */
const BETWEEN = 3;
/** What stands over a table and goes with it: the heading it stands under, by its words, and what is between them. */
function leadOf(n: PageNote, laid: Laid): string {
  const { lines } = laid;
  const first = lineOf(lines, /\{([0-9a-z]{6})\}/u.exec(n.key)?.[1] ?? "");
  const over = lines.slice(0, Math.max(0, first)).filter((l) => l.draws.words.length > 0);
  const k = over.findLastIndex((l) => l.heading !== undefined || l.row !== undefined);
  const heading = over[k];
  const between = over.length - 1 - k;
  if (heading?.heading === undefined || between > BETWEEN) return /^table split/u.test(n.key) ? "the heading and the lines right over it that lead to it" : "the heading and the lines right over the table that lead to it";
  return `the heading ${drawnAt(laid, heading.anchor)} over it${between === 0 ? "" : ` and the ${between === 1 ? "line" : `${between} lines`} between them`}`;
}

/** Of a table whose last row a page's end cuts: kept whole, that row would stand on the next page alone. */
const LAST_CUT = "Keep each row of the table on one page (w:cantSplit), and its first two and its last two rows together (w:keepNext in the paragraphs of the first row and of the last but one)";
function cutsLast(n: PageNote, { lines, placing }: Laid): boolean {
  const cut = lines[placing.ends[n.page - 1]?.last ?? -1];
  const rows = cut?.row === undefined ? [] : rowsIn(lines, cut.row.table);
  return n.key.startsWith("row ") && rows.length > 2 && cut?.anchor === rows.at(-1);
}

function fixOf(n: PageNote, laid: Laid): string {
  if (cutsLast(n, laid)) return LAST_CUT;
  const known = FIXES.find(([is]) => is.test(n.key))?.[1].replace(LEAD, () => leadOf(n, laid));
  if (known !== undefined) return /, without the empty /u.test(n.fix) || n.fix.startsWith("Without the empty") ? `${known}, and take out the empty lines under it` : known;
  // The first way it gives needs no line of a folder.
  return upper(n.fix.split(/ \(|; or |, or /u)[0] ?? n.fix);
}

/** The same for the same words in another reading of the file, whose lines have other anchors. */
const sameNote = (n: PageNote, laid: Laid): string => `${kindOf(n)} ${wordsOf(n, laid)}`;

/** The notes on `now` that the file as it was gave no cause for. */
export function newNotes(notes: readonly PageNote[], now: Laid, had: readonly PageNote[], was: Laid): PageNote[] {
  const placed = (laid: Laid) => (n: PageNote): Placed => ({ kind: kindOf(n), words: wordsOf(n, laid), page: n.page });
  const lines = new Set(now.lines.map(firstOf));
  return newSince(notes, had, { now: placed(now), was: placed(was) }, (words) => lines.has(words));
}

/** Kinds that leave a page a person would call broken; the others are a page's end that could be better. */
const BROKEN = /^(?:foot|empty page)/u;

export const pageSaid = (n: PageNote, laid: Laid): Finding => ({
  key: `page ${sameNote(n, laid)}`,
  at: `${n.at}, as LibreOffice ends the pages`,
  seen: plain(n.seen, laid).replace(/ by this session's (?:changes|lines? .*)$/u, " by what stands before it now"),
  fix: fixOf(n, laid),
  rank: BROKEN.test(n.key) ? 1 : 2,
});

const isHeading = (n: PageNote): boolean => n.key.startsWith("heading ");
/** Whether a line or two stand between the heading and the page's foot. */
const hasUnder = (n: PageNote): boolean => /\blines? under (?:it|them), /u.test(n.seen);

/** The one line under the heading of a note, and what it begins with up to its colon: "Last read". */
const UNDER = /\blines? under (?:it|them), \{([0-9a-z]{6})\} "([\p{L}][\p{L} ]{2,28}):/u;

/** The other headings with a line under them that begins as the one of this note does: a page ends with one of those once this one has gone over. */
function alikeUnder(n: PageNote, { lines }: Laid): string {
  const [, anchor, label = ""] = UNDER.exec(n.seen) ?? [];
  if (anchor === undefined) return "";
  const begins = `${label.toLowerCase()} `;
  const others = lines.filter((l, k) => l.anchor !== anchor && l.heading === undefined && lines[k - 1]?.heading !== undefined && l.words.startsWith(begins)).length;
  return others === 0 ? "" : `, and on the ${others === 1 ? "other heading" : `${others} other headings`} with a line "${label}:" under ${others === 1 ? "it" : "them"}, and on that line, so that no page ends so next`;
}

/** The headings that end a page, all as one: one mend serves them. */
function headingsSaid(all: readonly PageNote[], laid: Laid): Finding[] {
  const [first] = all;
  if (first === undefined) return [];
  const fix = `Set "keep with next" (w:keepNext) on ${all.length === 1 ? "the heading" : "each heading"}${all.some(hasUnder) ? " and on what stands under it there" : ""}`;
  if (all.length === 1) return [{ ...pageSaid(first, laid), fix: `${fix}${alikeUnder(first, laid)}` }];
  const names = all.map((n) => /\{[0-9a-z]{6}\} ("[^"]+")/u.exec(n.seen)?.[1] ?? "");
  return [
    {
      key: `page headings ${names.join("|")}`,
      at: `pages ${listed(all.map((n) => String(n.page)))}, as LibreOffice ends the pages`,
      seen: `each ends with a heading${all.every(hasUnder) ? " and a line" : ""}, and what it heads starts the next page: ${listed(names)}`,
      fix,
      rank: 2,
    },
  ];
}

export const pagesSaid = (notes: readonly PageNote[], laid: Laid): Finding[] => [
  ...notes.filter((n) => !isHeading(n)).map((n) => pageSaid(n, laid)),
  ...headingsSaid(notes.filter(isHeading), laid),
];

/** Pages between others with nothing on them but what each page repeats, which no line of the text asks for twice. */
export function emptyPages({ pages, lines, placing }: Laid): PageNote[] {
  const drawn = placing.of.map((of) => of.filter((at) => at >= 0));
  return pages.flatMap((p, i): PageNote[] => {
    if (i === 0 || (placing.body[i] ?? []).includes(true)) return [];
    const [last, next] = [Math.max(-1, ...drawn.slice(0, i).flat()), Math.min(lines.length, ...(drawn[i + 1] ?? []))];
    const then = lines[next];
    if (last < 0 || then === undefined || next <= last) return [];
    const between = lines.slice(last + 1, next);
    if (between.some((l) => l.draws.object === true) || then.draws.object === true) return [];
    const blank = between.some((l) => l.breaks !== true && l.draws.words.length === 0);
    const fix = blank ? "Take out the empty lines before it" : "Take out one of the page breaks before it";
    return [{ key: `empty page before {${then.anchor}}`, page: p.page, at: `page ${p.page}`, seen: "it is empty", fix }];
  });
}

/** The same of a file whose pages are not drawn, by its breaks alone. */
export const emptyBetweenSaid = (pages: readonly EmptyPage[]): Finding[] =>
  [...Map.groupBy(pages, (p) => p.before)].map(([before, [first, ...more]]) => ({
    key: `empty page before ${before}`,
    at: `before "${before}"`,
    seen: `${more.length > 0 ? `${more.length + 1} empty pages stand` : "an empty page stands"} there, as ${first?.lines === true && more.length === 0 ? "only empty lines stand between a page break and that paragraph, which begins on a new page by itself" : "page breaks follow one another with no words between"}`,
    fix: first?.lines === true && more.length === 0 ? "Take out the page break and the empty lines" : `Leave one page break of the ${more.length + 2}`,
    rank: 2,
  }));

/** Drawn as a line to write on, or as dots that lead to nothing. */
const RULED = /^[\s_.…-]*$/u;

/** A last page with no words on it, where the lines to write on or the empty rows of the page before ran over. */
export function ruledEnd({ pages, lines, placing }: Laid): PageNote[] {
  const i = pages.length - 1;
  const last = pages[i];
  if (last === undefined || i < 1) return [];
  const body = last.lines.filter((_, k) => placing.body[i]?.[k] === true);
  if (!body.every((l) => RULED.test(l))) return [];
  const from = lines.findLastIndex((l) => l.draws.words.length > 0) + 1;
  const tail = lines.slice(from);
  if (from === 0 || tail.length === 0 || tail.some((l) => l.breaks === true || l.pageBreak === true || l.draws.object === true)) return [];
  const fix = "Take out as many of them as stand on it, so that the file ends on the page before";
  return [{ key: `ruled end ${i}`, page: last.page, at: `page ${last.page}`, seen: "it holds no words, only lines to write on or empty lines that ran over from the page before", fix }];
}
