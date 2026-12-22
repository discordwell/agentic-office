// A line typed in the wrong file of the folder: a look, a table, a width or a rule in a sheet's file goes in format.md,
// how a sheet shows and prints in book.md, a chart in charts.md, a formula typed in format.md in its sheet's file. A line
// is moved only where its words are plainly of the other file: a sheet's range line would write `table Fees` into every
// cell of its range, while `B4: bold` alone may be what a cell is to say, and stays, but where another line typed in the
// same save gives the cell its content: a look is then all it can mean.
import { parseA1, type Area } from "@agentic-office/types";
import { blockOf } from "./blocks.ts";
import { bookWords } from "./book-lines.ts";
import { propOf } from "./look-props.ts";
import { FILTER_WORD, isFilterAsk } from "./filter-line.ts";
import { isMergeAsk, mergeWord } from "./merge-line.ts";
import { plainlyTyped } from "./look-words.ts";
import { ruleOfWords } from "./rule-words.ts";
import { lineNamed } from "./look-lines.ts";
import { parseSheet } from "./parse.ts";
import { pieceOf, runParted } from "./run-words.ts";
import { cellKey, type SheetLayout } from "./sheet.ts";
import { SHOWN_ONLY } from "./shown.ts";
import { withCells } from "./side-by-side.ts";
import { noneOf } from "./taken-off.ts";

export type Place = "format.md" | "book.md" | "charts.md" | "sheet";
/** Where a line goes and how it reads there: the words of its sheet's line for book.md, else a line of the file. */
export interface Elsewhere {
  readonly place: Place;
  readonly text: string;
}

const CHART = /^chart(?: \d+)?: \S/iu;
const RULE = /^(?:conditional|validation) \$?[A-Z]{1,3}\$?\d+/iu;
const ADDRESS = /^(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|[A-Z]{1,3}:[A-Z]{1,3}|\d+:\d+):? +([^\s·].*)$/iu;
const TABLE = /^table(?: ([\p{L}_][\p{L}\p{N}_.]*))?(?: on| at)?:? (\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+)$/iu;
const WIDTHS = /^widths?:? (?=[A-Z]{1,3}(?::[A-Z]{1,3})? )/iu;
const WIDTH =
  /^(?:col(?:umn)?s? )?([A-Z]{1,3})(?:(?::| to |-)([A-Z]{1,3}))?:? (?:width:? |is |wide )?(\d+(?:\.\d+)?|fit)(?: wide| characters?)?$/iu;
/** Words that are of a look and nothing else, whatever the cell. */
const PLAINLY =
  /^(?:(?:fill|color) [0-9A-F]{6}|align (?:left|center|right)|vertical (?:top|center|middle)|like (?:\S+!)?[A-Z]{1,3}\d+|number \S*[#0@%]\S*|(?:top|bottom) border.*|border (?:thin|medium|thick|double).*)$/iu;
/** Words of a look that no save of a range writes as text: they are refused in format.md where it takes none. */
const NEAR = /^(?:hidden|(?:height|width) \S+|shrink to fit|(?:super|sub)script|double underlined?|align(?:ed)? justif(?:y|ied)|merge across)$/iu;

/** The words of a look, whatever joins them: ` · `, a comma, `and` or a space. */
const partsOf = (words: string): string[] => words.split(" · ").flatMap((w) => runParted(w.trim()) ?? [w.trim()]);
const isLook = (word: string): boolean =>
  noneOf(word) !== null ||
  SHOWN_ONLY.test(word) ||
  NEAR.test(word) ||
  mergeWord(word) !== null ||
  FILTER_WORD.test(word) ||
  plainlyTyped(word).every((w) => SHOWN_ONLY.test(w) || propOf(w, true, {}) === null);

/** How a word reads: of a look alone; `loose`, of a look or what a cell may say, `Date`; null for no look. A zero is a value. */
const readsAs = (word: string): "known" | "loose" | null =>
  isLook(word) || (/^[^A-Za-z]*#[^A-Za-z]*$/u.test(word) && pieceOf(word) !== null) ? "known" : /^\D?0$/u.test(word) ? null : pieceOf(word);

/** `A:C 12`, a word of a widths line, from the ways one is typed; null for other words. */
function widthTyped(t: string): string | null {
  const m = WIDTH.exec(t);
  // `A 20` alone names no width: it says so, or its column has a colon.
  if (m === null || !(/wid|^col/iu.test(t) || /^[A-Z:]+: /iu.test(t))) return null;
  const [, a = "", z = a, n = ""] = m;
  const cols = a.toUpperCase() === z.toUpperCase() ? a : `${a}:${z}`;
  return `${cols.toUpperCase()} ${n.toLowerCase()}`;
}

/** `header: bold` outside book.md may be said of the first row, not of the page's own header. */
const HEADED = /^(?:header|footer):/iu;
const HEIGHTS = /^(?:row )?heights?:? (?=(?:rows? )?\d+(?:(?: to |[:-])\d+)? (?:fit|\d))/iu;

/** A widths line of format.md, from the ways one is typed; null for a line of another kind. */
function widthsTyped(t: string): string | null {
  const one = widthTyped(t.replace(/^width:? (?=[A-Z]{1,3}\b)/iu, "column "));
  if (one !== null) return `widths: ${one}`;
  return WIDTHS.test(t) ? `widths: ${t.replace(WIDTHS, "")}` : null;
}

/** A range line's words that are a rule's without its first word: `red when value > 100`, `takes one of: Yes, No`. */
function ruleTyped(range: string, words: string): string | null {
  if (/^takes one of: \S/iu.test(words)) return `validation ${range}: ${words}`;
  return / (?:when|if|where) |^(?:colou?r scale|data bars?)\b/iu.test(words) && "rule" in ruleOfWords(words, new Set(), new Map())
    ? `conditional ${range}: ${words}`
    : null;
}

/** A drop-down list's choices as they are said otherwise: `one of Yes, No`, `list: Yes, No`, `dropdown (from D2:D9)`. */
const CHOICES = /^(?:(?:takes |is |must be |only )?one of|(?:data )?validation(?: list)?|(?:drop-?down|pick ?list)(?: list)?(?: of)?|list(?: of)?)(:)? (?=\S)/iu;
/** What format.md's own line says of a range that is a rule's, its first word left out. */
function ruleSaid(range: string, words: string): string | null {
  const m = CHOICES.exec(words);
  if (m === null) return ruleTyped(range, words);
  const said = words.slice(m[0].length).trim();
  // `one of North, South or East`, as a sentence ends its list; after a colon each choice stands as typed.
  const choices = m[1] === undefined ? said.replace(/,? or (?=[^,]+$)/iu, ", ") : said;
  return /,|^\(from /iu.test(choices) ? `validation ${range}: takes one of: ${choices}` : null;
}
const RULE_NAMED = /^(conditional(?: format(?:ting)?)?|(?:data )?validation)(?: on| for)? (\$?[A-Z]{1,3}\$?\d.*?): (\S.*)$/iu;
/** A rule's line as the file has it, from the ways its first word and a list's choices are typed; null for another line. */
function ruleLine(t: string): string | null {
  const [, head = "", ranges = "", words = ""] = RULE_NAMED.exec(t) ?? [];
  if (head !== "") return /^c/iu.test(head) ? `conditional ${ranges}: ${words}` : (CHOICES.test(words) ? ruleSaid(ranges, words) : null) ?? `validation ${ranges}: ${words}`;
  const m = ADDRESS.exec(t);
  return m === null ? null : ruleSaid((m[1] ?? "").replaceAll("$", "").toUpperCase(), m[2] ?? "");
}

/** The cells of a sheet's file that the lines typed in it give their contents, those that may be looks aside. */
export type Given = ReadonlySet<string>;
const NONE_GIVEN: Given = new Set();
const areaOf = (range: string): Area | null => {
  const parsed = parseA1(range.replaceAll("$", ""));
  return parsed.ok ? parsed.range : null;
};
const keysOf = (a: Area): string[] =>
  Array.from({ length: a.bottom - a.top + 1 }, (_, r) => Array.from({ length: a.right - a.left + 1 }, (_, c) => cellKey(a.top + r, a.left + c))).flat();
/** Whether any of a line's cells is given; the cells of whole columns are not looked at. */
const meets = (a: Area, given: Given): boolean =>
  given.size > 0 && (a.bottom - a.top + 1) * (a.right - a.left + 1) <= 100_000 && keysOf(a).some((k) => given.has(k));

/** An addressed line's look, or null where its words may be what its cells are to say. */
function lookTyped(range: string, words: string, given: Given): string | null {
  const area = areaOf(range);
  const one = area !== null && area.top === area.bottom && area.left === area.right;
  const parts = partsOf(words);
  const read = parts.map(readsAs);
  const [all, sure] = [read.every((r) => r !== null), read.includes("known")];
  const line = `${range.replaceAll("$", "").toUpperCase()}: ${words}`;
  if (all && sure && (!one || words.includes(" · ") || parts.some((w) => PLAINLY.test(w)))) return line;
  // Over a cell that has its content on another line, a look; its words of none are refused there by name.
  if (area !== null && (all || (sure && parts.length > 1)) && meets(area, given)) return line;
  return one || area === null ? null : ruleTyped(line.slice(0, line.indexOf(": ")), words);
}

/** The word of a look that a cell line gives as its cell's whole text, which it writes there; null for other text. */
export function lookAsText(line: string): { readonly at: string; readonly word: string } | null {
  const [, at = "", word = ""] = /^([A-Z]{1,3}\d+): (\S.*)$/iu.exec(line.trim()) ?? [];
  return at !== "" && isLook(word) ? { at: at.toUpperCase(), word } : null;
}

const inFormat = (text: string): Elsewhere => ({ place: "format.md", text });

/** Those cells of a sheet's file, `base` its layout. */
export function givenBy(lines: readonly string[], base: SheetLayout | undefined): Given {
  const laid = new Set((base?.text ?? "").split("\n"));
  const mayLook = (l: string): boolean => {
    const [, range = "", words = ""] = ADDRESS.exec(l.trim()) ?? [];
    return range !== "" && partsOf(words).some((w) => readsAs(w) !== null);
  };
  const typed = lines.map((l) => (laid.has(l) || mayLook(l) ? "" : l)).join("\n");
  const out = new Set<string>();
  for (const p of parseSheet(withCells(typed, base, "")?.text ?? typed)) {
    if (p.kind === "cell" && p.text !== "") out.add(p.key);
    else if (p.kind === "range" && p.text !== "") for (const k of keysOf(p.area)) out.add(k);
    else if (p.kind === "row") for (const [k, text] of p.cells.entries()) if (text !== "") out.add(cellKey(p.row, (blockOf(base?.blocks ?? [], p.row)?.left ?? 1) + k));
  }
  return out;
}

/** Where a line typed in a sheet's file goes when it is no line of that file; null for one that stays. */
export function fromSheetFile(line: string, given: Given = NONE_GIVEN): Elsewhere | null {
  const t = line.trim();
  const lines = lineNamed(t);
  if (lines !== t && partsOf(lines.slice(lines.indexOf(": ") + 2)).every((w) => readsAs(w) !== null)) return inFormat(lines);
  if (CHART.test(t)) return { place: "charts.md", text: t };
  if (RULE.test(t)) return inFormat(t);
  const table = TABLE.exec(t);
  if (table !== null) return inFormat(`${table[2]}: table${table[1] === undefined ? "" : ` ${table[1]}`}`);
  const widths = widthsTyped(t) ?? (HEIGHTS.test(t) ? `heights: ${t.replace(HEIGHTS, "")}` : null);
  if (widths !== null) return inFormat(widths);
  const m = ADDRESS.exec(t);
  const look = m === null ? null : lookTyped(m[1] ?? "", m[2] ?? "", given);
  if (look !== null) return inFormat(look);
  // Whole columns and rows are no address of a sheet's file, so what is said of them is a look, known or not.
  if (m !== null && /^(?:[A-Z]+:[A-Z]+|\d+:\d+)$/iu.test(m[1] ?? "")) return inFormat(t);
  const book = m === null && !HEADED.test(t) ? bookWords(t) : null;
  return book === null ? null : { place: "book.md", text: book };
}

/** The same for a line under a sheet's heading in format.md; a width typed another way is put as the file has it. */
export function fromFormatFile(line: string): Elsewhere | null {
  const t = line.trim();
  if (CHART.test(t)) return { place: "charts.md", text: t };
  if (/^\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?: =\S/iu.test(t)) return { place: "sheet", text: t };
  if (/^(?:widths|heights): /u.test(t)) return null;
  if (isMergeAsk(t) || isFilterAsk(t)) return { place: "sheet", text: t };
  const widths = widthsTyped(t) ?? (HEIGHTS.test(t) ? `heights: ${t.replace(HEIGHTS, "")}` : null);
  if (widths !== null) return inFormat(widths);
  const book = ADDRESS.test(t) || HEADED.test(t) ? null : bookWords(t);
  if (book !== null) return { place: "book.md", text: book };
  const rule = ruleLine(t);
  return rule === null || rule === t ? null : inFormat(rule);
}
