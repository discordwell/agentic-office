// The look a Word file lost as a whole, in one line: the paper, the typeface, the tables' lines and what else a script
// that writes a file again from an empty document leaves as its library has it. Pages that are Letter now, and tables made
// again with no lines or no shading, are said whoever made them so, but not a table whose lines were taken off where it
// stands, as a wish; the rest, which people also ask for, only beside one of these or where the file was made anew.
import { bagOf, similarity } from "../../core/compare/align.ts";
import { ISO_PAPERS, isPaper, paperOfLanguage, type SectionSetup } from "../../core/index.ts";
import { madeAnew } from "./made-anew.ts";
import { listed, type Finding } from "./things.ts";
import { dressOf, turnsOf, type Dress, type Turns } from "./word-dress.ts";
import { faceName, faceTurned, isStock, wholeLook } from "./whole-look.ts";
import type { ParaPairs, TextPara, WordRead } from "./word-read.ts";

/** The colours that the heading styles of libraries and Word have. */
const STOCK_COLOURS = new Set(["", "365F91", "4F81BD", "2F5496", "1F3763", "2E74B5", "1F4D78", "0F4761"]);
const PAPERS = [...ISO_PAPERS, ["Letter", 12240, 15840], ["Legal", 12240, 20160]] as const;
/** The paper a library starts a file on. */
const STARTS = "Letter";
/** In twentieths of a point: 3 mm. */
const SEEN = 170;
const INDENT = 200;
const SPACING = 0.14;
/** Half of the shorter text stands in both, or the new file is another document, as a letter written out of a case file. */
const SAME = 0.5;
/** All but so few paragraphs that stand for one another, whatever their words, are a text in another language. */
const EACH = 0.9;

type Page = Pick<SectionSetup, "width" | "height" | "margins">;
const sides = ({ width, height }: Page): [number, number] => [Math.min(width, height), Math.max(width, height)];
const metric = (p: Page): boolean => ISO_PAPERS.some(([, s, l]) => isPaper(...sides(p), s, l));
const cm = (twips: number): string => String(Math.round(twips / 56.7) / 10);
const inches = (twips: number): string => String(Math.round(twips / 14.4) / 100);

function paperName(p: Page): string {
  const [short, long] = sides(p);
  return PAPERS.find(([, s, l]) => isPaper(short, long, s, l))?.[0] ?? `${cm(short)} × ${cm(long)} cm`;
}
function paper(a: Page | null, b: Page | null): string[] {
  if (a === null || b === null) return [];
  const moved = sides(a).some((side, k) => Math.abs(side - (sides(b)[k] ?? 0)) >= SEEN);
  return moved ? [`${paperName(b)} pages (${paperName(a)} before)`] : [];
}
const MARGINS = ["top", "right", "bottom", "left"] as const;
function margins(a: Page | null, b: Page | null): string[] {
  if (a === null || b === null || MARGINS.every((s) => Math.abs(a.margins[s] - b.margins[s]) < SEEN)) return [];
  const [write, unit] = metric(a) || metric(b) ? [cm, "cm"] : [inches, "in"];
  const [was, now] = [a, b].map((p) => MARGINS.map((s) => write(p.margins[s])));
  const said = (all: readonly string[] = []): string => (new Set(all).size === 1 ? (all[0] ?? "") : all.join("/"));
  return [`margins of ${said(now)} ${unit} from the top round (${said(was)} before)`];
}

const inColour = (c: string): string => (c === "" ? "black" : `#${c}`);
function lie(turn: Turns["lie"]): string[] {
  if (turn === null) return [];
  const [a, b] = turn;
  return [
    ...(a.align === "both" && ["left", "start"].includes(b.align) ? ["text ragged at the right (justified before)"] : []),
    ...(a.first >= INDENT && b.first === 0 ? ["paragraphs with no first-line indent (each had one)"] : []),
    ...(a.line > 0 && b.line > 0 && Math.abs(a.line - b.line) >= SPACING ? [`line spacing ${b.line.toFixed(2)} (${a.line.toFixed(2)} before)`] : []),
  ];
}
function headings(turn: Turns["headings"]): string[] {
  if (turn === null || !STOCK_COLOURS.has(turn[1].colour)) return [];
  const [a, b] = turn;
  const said = (l: typeof a): string => [...(isStock(b.font, a.font) ? [faceName(l.font)] : []), ...(a.colour === b.colour ? [] : [inColour(l.colour)])].join(", ");
  return said(b) === "" ? [] : [`headings in ${said(b)} (${said(a)} before)`];
}
/** The language of a mark without its country, "en" of "en-GB" and of "en_GB"; "" for a mark that names none, as "x-none". */
const landless = (tag: string): string => /^([a-z]{2,3})(?![a-z])/iu.exec(tag)?.[1]?.toLowerCase() ?? "";
function language(was: string, now: string): string[] {
  const [a, b] = [landless(was), landless(now)];
  if (a === "" || b === "" || a === b) return [];
  const names = new Intl.DisplayNames("en", { type: "language" });
  return [`words marked as ${names.of(b) ?? b} (${names.of(a) ?? a} before)`];
}

/** Whether most of the old file's tables had it, and none of the new one's has. */
const lost = (a: Dress["tables"], b: Dress["tables"], what: "lined" | "shaded" | "bold"): boolean =>
  a[what] > 0 && a[what] * 2 >= a.all && b.all * 2 >= a.all && b[what] === 0;
function tables(a: Dress["tables"], b: Dress["tables"]): string[] {
  const bare = [...(lost(a, b, "lined") ? ["lines"] : []), ...(lost(a, b, "shaded") ? ["shading"] : []), ...(lost(a, b, "bold") ? ["bold first row"] : [])];
  const which = b.all === 1 ? "its table" : `any of its ${b.all} tables`;
  return [
    ...(bare.length === 0 ? [] : [`no ${listed(bare).replace(" and ", " or ")} in ${which} (there before)`]),
    ...(a.repeating > 0 && b.long > 0 && b.repeating === 0 ? ["no first row that stands again on a long table's next page (there before)"] : []),
    ...(a.right * 2 > a.figures && b.right === 0 && b.figures * 2 > a.figures ? ["figures at the left of their cells (at the right before)"] : []),
  ];
}

/** The paragraphs that both files have in about the same words, and those of the shorter and of the longer one, of `which`. */
function shared(was: WordRead, now: WordRead, pairs: ParaPairs, which: (p: TextPara) => boolean = () => true): { readonly kept: number; readonly few: number; readonly many: number } {
  const [a, b] = [was, now].map((r) => r.paras.filter((p) => p.words !== "" && which(p)).length);
  const kept = [...pairs.to].filter(([x, y]) => which(x) && which(y) && similarity(bagOf(x.words), bagOf(y.words)) >= SAME).length;
  return { kept, few: Math.min(a ?? 0, b ?? 0), many: Math.max(a ?? 0, b ?? 0) };
}
/** Whether the new file holds the old one's text, in its own words or, paragraph for paragraph, in others. */
function sameText(was: WordRead, now: WordRead, pairs: ParaPairs): boolean {
  const { kept, few, many } = shared(was, now, pairs);
  return kept >= few * SAME || pairs.to.size >= many * EACH;
}
/** Whether it is the old one worked over, and no extract of it, translation or longer text that took it in, by the text
 *  outside its tables where it has any there. */
export function sameFile(was: WordRead, now: WordRead, pairs: ParaPairs): boolean {
  const outside = shared(was, now, pairs, (p) => !p.cell);
  const { kept, many } = outside.few > 0 ? outside : shared(was, now, pairs);
  return kept * 2 >= many;
}

/** Whether the new file is another document, written beside the old one with a look of its own. */
export const anotherOne = (was: WordRead, now: WordRead, pairs: ParaPairs): boolean => madeAnew(was.doc, now.doc) && !sameText(was, now, pairs);

export function rebuiltFindings(was: WordRead, now: WordRead, pairs: ParaPairs): Finding[] {
  const [a, b] = [dressOf(was), dressOf(now)];
  if (a === null || b === null || !sameText(was, now, pairs)) return [];
  const sheet = paper(a.page, b.page);
  const anew = madeAnew(was.doc, now.doc);
  // A file worked over for readers in America, its words marked as theirs, goes on their paper.
  const american = !anew && paperOfLanguage(b.language) === "letter" && paperOfLanguage(a.language) !== "letter";
  const letter = sheet.length > 0 && b.page !== null && paperName(b.page) === STARTS && !american;
  const again = b.tables.grids.some((g) => !a.tables.grids.includes(g));
  const bare = again && (lost(a.tables, b.tables, "lined") || lost(a.tables, b.tables, "shaded"));
  if (!letter && !bare && !anew) return [];
  const turns = turnsOf(was, now, pairs);
  const all = [...sheet, ...margins(a.page, b.page), ...faceTurned(turns.text), ...lie(turns.lie), ...headings(turns.headings), ...tables(a.tables, b.tables), ...language(a.language, b.language)];
  const [name] = b.page !== null && sheet.length > 0 && all.length === 1 ? [paperName(b.page)] : [];
  return wholeLook("the file", all).map((f) => (name === undefined ? f : { ...f, paper: name }));
}
