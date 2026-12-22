// What a person would mind of where a Word file's pages end: a heading at a page's foot with its text over the page, a
// table's row cut in two, a page that holds a few lines or the lines to sign alone. Each names its place, what stands
// there, and the words on a line of the folder that put it right. Nothing is said of an end that is not known, nor of
// one the file asks for by a page break.
import {
  headlessBreaks,
  loneRows,
  rowsIn,
  type BodyLine,
  type PageSpan,
} from "./page-lines.ts";
import { loneHeads } from "./lone-head.ts";
import { fullNotes } from "./full-page.ts";
import type { PageEnd } from "./page-ends.ts";
import { asked, empties, isShort, nameOf, quoted, type Laid, type PageNote } from "./page-note.ts";
import { tailNotes } from "./page-tails.ts";
import { splitTables } from "./split-table.ts";

/** Bold lines each over plain text, this many at least, are a file's headings made by hand. */
const BY_HAND = 3;

/** The lines that head the text under them: headings, and a file's bold lines where it makes its headings so. */
function headings(lines: readonly BodyLine[]): Set<number> {
  const hand = lines.flatMap((l, i) => {
    const next = lines.slice(i + 1).find((x) => x.draws.words.length > 0 || x.table !== undefined);
    return l.draws.bold === true && next !== undefined && next.draws.bold !== true ? [i] : [];
  });
  return new Set([
    ...lines.flatMap((l, i) => (l.heading === true ? [i] : [])),
    ...(hand.length >= BY_HAND ? hand : []),
  ]);
}

/** The lines that end a page and head the text on the next: headings one under the other, and a short line under them. */
interface Foot {
  readonly heads: readonly number[];
  /** The one short line under them, a date or a name; none where a heading ends the page. */
  readonly short?: number;
}

function footOf({ lines, placing }: Laid, e: PageEnd, i: number, heads: ReadonlySet<number>): Foot | null {
  const last = lines[e.last];
  const next = lines[e.next];
  const under = !heads.has(e.last);
  if (under && (last === undefined || !isShort(last) || (placing.of[i] ?? []).filter((k) => k === e.last).length > 1))
    return null;
  // A heading with one line under it, before the next heading, has all its text, and a list's first item is text.
  if (under && (next === undefined || heads.has(e.next) || last?.item === true)) return null;
  const out: number[] = [];
  for (let k = under ? e.last - 1 : e.last; heads.has(k); k--) out.unshift(k);
  if (out.length === 0 || (out[0] ?? 0) <= (placing.ends[i - 1]?.next ?? 0)) return null;
  return { heads: out, ...(under ? { short: e.last } : {}) };
}

const named = (laid: Laid, i: number, at: number): string => `${nameOf(laid.lines, at)} ${quoted(laid, i, at)}`;

/** What a page's foot shows, and the word that takes its lines to their text. */
function footSaid(laid: Laid, e: PageEnd, i: number, { heads, short }: Foot): Pick<PageNote, "seen" | "fix"> | null {
  const { lines } = laid;
  const under = empties(lines, e);
  const all = short === undefined ? heads : [...heads, short];
  const loose = all.filter((k) => lines[k]?.keeps !== true).map((k) => nameOf(lines, k));
  if (loose.length === 0 && under.length === 0) return null;
  const names = heads.map((k) => named(laid, i, k)).join(" and ");
  const one = all.length === 1;
  const heading = `the ${heads.length === 1 ? "heading" : "headings"} ${names}`;
  const what = short === undefined ? heading : `${heading} and the one short line under ${heads.length === 1 ? "it" : "them"}, ${named(laid, i, short)}`;
  const empty = `the empty ${under.length === 1 ? "line" : "lines"} ${under.map((k) => nameOf(lines, k)).join(", ")} under ${one ? "it" : "them"}`;
  const them = one ? "the heading" : "them";
  return {
    seen: `its last ${one ? "line is" : "lines are"} ${what}, and the text under ${one ? "it" : "them"} starts page ${e.page + 1}`,
    fix:
      loose.length === 0
        ? `Without ${empty}, ${one ? "the heading goes" : "they go"} there with ${one ? "its" : "their"} text`
        : `[keep with next] on ${loose.join(", ")}${under.length === 0 ? "" : `, without ${empty},`} takes ${them} there with ${one ? "its" : "their"} text`,
  };
}

/**
 * Each heading that ends a page, its text on the next. One that keeps with the next is moved along by Word, unless an
 * empty line stands under it, which it then keeps with.
 */
function headingNotes(laid: Laid): PageNote[] {
  const { lines, placing } = laid;
  const heads = headings(lines);
  return placing.ends.flatMap((e, i): PageNote[] => {
    if (e === null || e.within || asked(lines, e)) return [];
    const foot = footOf(laid, e, i, heads);
    const said = foot === null ? null : footSaid(laid, e, i, foot);
    if (foot === null || said === null) return [];
    const key = `heading ${nameOf(lines, foot.heads.at(-1) ?? 0)}`;
    return [{ key, page: e.page, at: `page ${e.page}`, ...said }];
  });
}

/** A cut row that starts above this share of a page is a tall one: moved whole, it would leave the page half empty. */
const LOW = 0.6;

/** Each table with a row cut in two by a page's end, once. */
function rowNotes(laid: Laid): PageNote[] {
  const { lines, placing, pages } = laid;
  const said = new Set<string>();
  return placing.ends.flatMap((e, i): PageNote[] => {
    const row = e === null || !e.within ? undefined : lines[e.last]?.row;
    if (e === null || row === undefined || row.layout || said.has(row.table)) return [];
    const top = Math.min(
      ...(pages[i]?.lines ?? []).flatMap((_, k) =>
        placing.of[i]?.[k] === e.last ? [pages[i]?.tops?.[k] ?? 0] : [],
      ),
    );
    if (top < LOW) return [];
    said.add(row.table);
    return [
      {
        key: `row {${row.table}}`,
        page: e.page,
        at: `page ${e.page}`,
        seen: `it ends inside a row of the table {${row.table}}, ${nameOf(lines, e.last)} ${quoted(laid, i, e.last)}, whose other lines are on page ${e.page + 1}`,
        fix: "[rows not split] on the table's ⟦table⟧ line keeps each row on one page",
      },
    ];
  });
}

/** The folder lines each page opens and closes with, by index; null where an end of it is not known. */
export function spansOf({ lines, placing }: Laid): (PageSpan | null)[] {
  return placing.of.map((of, i) => {
    const own = of.filter((k) => k >= 0);
    const [before, end] = [placing.ends[i - 1], placing.ends[i]];
    if (own.length === 0 || before === null || end === null) return null;
    const first = before?.next ?? Math.min(...own);
    const last = end?.last ?? Math.max(...own);
    return lines[first] === undefined || last < first ? null : { first, last };
  });
}

/** Whether a table's first row heads its columns: all of it bold or filled, or words over a column of figures. */
function isHeaded(lines: readonly BodyLine[], table: string): boolean {
  const [first = "", ...rest] = rowsIn(lines, table);
  const own = (anchor: string): BodyLine | undefined => lines.find((l) => l.anchor === anchor);
  const head = own(first);
  if (head?.head === true) return true;
  const figures = (words: string): boolean => /\p{N}/u.test(words);
  const rows = rest.map((a) => own(a)?.draws.cells ?? []);
  return (head?.draws.cells ?? []).some((c, k) => {
    const under = rows.map((r) => r[k] ?? "").filter((w) => w !== "");
    return c !== "" && !figures(c) && under.length >= 2 && under.every(figures);
  });
}

/** A table's note, `page 3: the table {ab12cd} …: [words] …`, in its parts. */
const PARTS = /^(page (\d+)): (.*?\{([0-9a-z]{6})\}.*?): (\[.*)\.$/u;

function tableNote(kind: string, said: string): PageNote[] {
  const [, at = "", page = "", seen = "", table = "", fix = ""] = PARTS.exec(said) ?? [];
  return at === "" ? [] : [{ key: `${kind} {${table}}`, page: Number(page), at, seen, fix }];
}

/** The table a note is of. */
const tableOf = (n: PageNote): string => /\{([0-9a-z]{6})\}/u.exec(n.key)?.[1] ?? "";

/**
 * What a page's end does to a table: its first row alone, its last alone, or its rows on a page with no header over
 * them, where it has one. A table that splits between two rows under a header that repeats reads on.
 */
function tableNotes(laid: Laid): PageNote[] {
  const { pages, lines } = laid;
  const spans = spansOf(laid);
  const numbers = pages.map((p) => p.page);
  const heads = loneHeads(numbers, spans, lines);
  const repeats = new Set(lines.flatMap((l) => (l.row?.repeats === true ? [l.row.table] : [])));
  const splits = splitTables(pages, spans, lines, new Set(heads.map((h) => h.next)));
  const told = new Set([...heads, ...splits].map((h) => h.next));
  return [
    ...splits
      .flatMap((h) => tableNote("table split", h.said))
      .filter((n) => !repeats.has(tableOf(n)) && isHeaded(lines, tableOf(n))),
    ...headlessBreaks(numbers, spans, lines, told, Infinity)
      .flatMap((s) => tableNote("no header row", s))
      .filter((n) => isHeaded(lines, tableOf(n))),
    ...heads.flatMap((h) => tableNote("table start", h.said)),
    ...loneRows(numbers, spans, lines, told).flatMap((s) => tableNote("last row", s)),
  ];
}

/** What is said of the pages, the worst first. */
export const pageNotes = (laid: Laid): PageNote[] => [
  ...tailNotes(laid),
  ...headingNotes(laid),
  ...rowNotes(laid),
];

/** The least of the faults: a page that holds a few lines, which is no fault where nothing can be cut. */
export const isFew = (n: PageNote): boolean => n.key.startsWith("alone");

/** What a save says of them, its tables' faults too, each thing once however many pages it runs over. */
export function saveNotes(laid: Laid): PageNote[] {
  const ends = pageNotes(laid);
  const all = [...ends.filter((n) => !isFew(n)), ...tableNotes(laid), ...ends.filter(isFew), ...fullNotes(laid)];
  return all.filter((n, i) => all.findIndex((x) => x.key === n.key) === i);
}
