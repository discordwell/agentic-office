// The receipt of a workbook made from a PDF's tables, in a reader's words: each sheet with its table's pages and what
// its figures became, each cell ao is not sure of by its address, and what of the PDF the workbook does not hold.
import type { PdfModel, TextLine } from "../../core/pdf/read/index.ts";
import { columnLetters } from "@agentic-office/types";
import { pagesWords } from "../word-from-pdf/said.ts";
import type { LostWords } from "./count.ts";
import type { FoundTable, Unread } from "./found.ts";
import type { BookSheet } from "./sheets.ts";
import { cellName } from "./write.ts";

const plural = (n: number, one: string, many = `${one}s`): string => `${n} ${n === 1 ? one : many}`;
const listed = (items: readonly string[]): string =>
  items.length < 2 ? items.join("") : `${items.slice(0, -1).join(", ")} and ${items.at(-1) ?? ""}`;

/** Most cells one kind of thing is named for on a sheet; the rest are counted. */
const MOST = 20;
const capped = (items: readonly string[]): string[] =>
  items.length <= MOST ? [...items] : [...items.slice(0, MOST), `${items.length - MOST} more`];

/** Columns as a range names them: "C:E and G". */
function columnRuns(cols: readonly number[]): string {
  const runs: [number, number][] = [];
  for (const c of cols) {
    const last = runs.at(-1);
    if (last !== undefined && last[1] === c - 1) last[1] = c;
    else runs.push([c, c]);
  }
  return listed(runs.map(([a, b]) => (a === b ? columnLetters(a + 1) : `${columnLetters(a + 1)}:${columnLetters(b + 1)}`)));
}

/** The columns of a sheet that hold a kind of value under their headings. */
const holding = (s: BookSheet, k: "number" | "date"): number[] =>
  Array.from({ length: s.cols }, (_, j) => j).filter((j) => s.cells.some((c) => c.col === j && c.cols === 1 && c.value.k === k));

function sheetSaid(s: BookSheet): string {
  const [numbers, dates] = [holding(s, "number"), holding(s, "date")];
  const kinds = [
    ...(numbers.length === 0 ? [] : [`numbers in ${columnRuns(numbers)}`]),
    ...(dates.length === 0 ? [] : [`dates in ${columnRuns(dates)}`]),
  ];
  const plain = (t: string): string => t.replace(/[^\p{L}\p{N}]/gu, "");
  const title = s.title === "" || plain(s.title) === plain(s.name) ? "" : ` (${s.title})`;
  const pages = s.page === s.last ? `page ${s.page}` : `pages ${s.page}-${s.last}`;
  const under = s.head === 0 ? "with no heading row" : `under ${plural(s.head, "heading row")}`;
  return `"${s.name}"${title}: ${pages}, ${plural(s.rows - s.head, "row")} ${under}, ${plural(s.cols, "column")}${kinds.length === 0 ? "" : `; ${kinds.join(", ")}`}.`;
}

function doubtsSaid(sheets: readonly BookSheet[]): string[] {
  const n = sheets.reduce((k, s) => k + s.doubts.length, 0);
  if (n === 0) return [];
  const lines = sheets.flatMap((s) => {
    const said = s.doubts.slice(0, MOST).map((d) => `  "${s.name}" ${cellName(d.row, d.col)}: ${d.said}`);
    return s.doubts.length > MOST ? [...said, `  "${s.name}": ${s.doubts.length - MOST} more cells of these kinds`] : said;
  });
  return [`Not sure of ${plural(n, "cell")}, so look at ${n === 1 ? "it" : "them"} beside the PDF; a figure or date not sure of is left as words:`, ...lines];
}

/** A footnote's words by its mark, on the pages of its table and under its first line. */
function noteOf(mark: string, t: FoundTable, pdf: PdfModel): string | null {
  const top = Math.min(...[...t.lines].filter((l) => pdf.pages[t.page - 1]?.lines.includes(l)).map((l) => l.rect.top));
  const starts = (l: TextLine): string | null => {
    const text = l.text.normalize("NFKC").trim();
    const rest = text.slice(mark.length).replace(/^[.):\s]+/u, "");
    return text.startsWith(mark) && /^\p{L}/u.test(rest) ? rest : null;
  };
  for (let page = t.page; page <= t.last; page++)
    for (const l of pdf.pages[page - 1]?.lines ?? []) {
      if (t.lines.has(l) || (page === t.page && l.rect.top < top)) continue;
      const words = starts(l);
      if (words !== null) return words;
    }
  return null;
}

function marksSaid(sheets: readonly BookSheet[], tables: readonly FoundTable[], pdf: PdfModel): string[] {
  const by = sheets.flatMap((s, k) => {
    const marks = [...new Set(s.marks.map((m) => m.said))];
    const t = tables[k];
    return t === undefined ? [] : marks.map((mark) => ({ s, mark, words: noteOf(mark, t, pdf), at: s.marks.filter((m) => m.said === mark).map((m) => cellName(m.row, m.col)) }));
  });
  if (by.length === 0) return [];
  return [
    "Footnote marks printed after a figure are not in its cell:",
    ...by.map(({ s, mark, words, at }) => `  "${s.name}" ${listed(capped(at))}: mark ${mark}${words === null ? "" : `, "${words}"`}`),
  ];
}

export interface ToSay {
  readonly file: string;
  readonly source: string;
  readonly pdf: PdfModel;
  readonly tables: readonly FoundTable[];
  readonly sheets: readonly BookSheet[];
  readonly unread: readonly Unread[];
  readonly scans: readonly number[];
  readonly lost: readonly LostWords[];
}

export function bookSaid(r: ToSay): string[] {
  const pages = r.pdf.pages.length;
  const of = `${r.source} (${plural(pages, "page")})`;
  const made = r.sheets.length === 1 ? `the one table of ${of}` : `the ${r.sheets.length} tables of ${of}, a sheet each`;
  const unread = new Set(r.unread.map((u) => u.page));
  const held = new Set(r.tables.flatMap((t) => Array.from({ length: t.last - t.page + 1 }, (_, k) => t.page + k)));
  const none = r.pdf.pages.flatMap((_, k) => (held.has(k + 1) || unread.has(k + 1) || r.scans.includes(k + 1) ? [] : [k + 1]));
  return [
    `Made ${r.file} from ${made}. ${r.source} is as it was.`,
    ...r.lost.map((l) => `NOT IN "${l.sheet}", though its table on page ${l.page} prints them: ${capped(l.words.map((w) => `"${w}"`)).join(", ")}. Put them in from the PDF.`),
    ...r.sheets.map(sheetSaid),
    ...doubtsSaid(r.sheets),
    ...marksSaid(r.sheets, r.tables, r.pdf),
    ...r.unread.map((u) => `Page ${u.page}: ${plural(u.rows, "line")} set as a table, from "${u.words}", fall into no columns ao can tell: they are in no sheet.`),
    ...(none.length === 0 ? [] : [`No table on ${pagesWords(none)}.`]),
    ...(r.scans.length === 0 ? [] : [`${pagesWords(r.scans).replace(/^p/u, "P")} ${r.scans.length === 1 ? "is a picture of a page (a scan)" : "are pictures of pages (scans)"}: a table there cannot be read without OCR, which ao does not do.`]),
    `The words outside ${r.sheets.length === 1 ? "the table" : "the tables"} are not in ${r.file}.`,
  ];
}
