// A sheet's `sort by Boat, then Day descending` line held against the sheet as the save's other lines leave it: the
// block whose headings it names, its rows but its heading and its total, and the columns in turn. A line that could
// mean two blocks, or names a column no block has, says what to write.
import { columnLetters, columnNumber, formatA1, type SheetKey, type SortRows } from "@agentic-office/types";
import { isFilled, listsIn, narrowed, regionsOf, shownText, TOTAL_LABEL } from "../../core/regions/index.ts";
import { readOf, refsIn } from "../../core/sheet-ops/index.ts";
import type { CellModel, Region, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { SortAsked } from "./parse.ts";

const DOWN =
  "descending|desc|z ?(?:to|-) ?a|(?:largest|highest|biggest|greatest|newest|latest|longest|most(?: recent)?) first|(?:high|large|new) to (?:low|small|old)";
const UP =
  "ascending|asc|a ?(?:to|-) ?z|(?:smallest|lowest|least|oldest|earliest|soonest|shortest) first|(?:low|small|old) to (?:high|large|new)";
const WAY = new RegExp(`^(.*?)[\\s,(]*\\b(?:(${DOWN})|(?:${UP}))\\)?$`, "iu");
const THEN = /\s*,\s*(?:and\s+)?(?:then\s+)?(?:by\s+)?|\s+(?:and\s+)?then\s+(?:by\s+)?/iu;

type Key = SortRows["by"][number];
export type SortFound = { readonly op: SortRows } | { readonly why: string };

/** The columns a line can name: a block's, or those of rows under no headings. */
interface Columns {
  readonly heads: readonly { readonly col: number; readonly header: string | null }[];
  readonly left: number;
  readonly right: number;
}

/**
 * The block and the columns that go with its rows: with those right beside it that stand under no heading, but for a
 * table's own, and only those up to the next empty column where the line names some.
 */
interface Block extends Columns {
  readonly r: Region;
  /** Its empty columns, which can part two lists that stand side by side. */
  readonly gaps: readonly number[];
}

function blockOf(sheet: SheetModel, r: Region, all: readonly Region[], cols: SortAsked["cols"]): Block {
  let { left, right } = r.range;
  const { top, bottom } = r.range;
  const others = all.filter((x) => x.id !== r.id && x.range.top <= bottom && x.range.bottom >= top);
  const filled = new Set(
    sheet.cells
      .rowNumbers()
      .filter((row) => row >= top && row <= bottom)
      .flatMap((row) => sheet.cells.row(row).flatMap((c) => (isFilled(c) ? [c.at.col] : []))),
  );
  const beside = (col: number): boolean =>
    filled.has(col) && !others.some((x) => x.range.left <= col && x.range.right >= col);
  if (r.source !== "excel_table") {
    while (left > 1 && beside(left - 1)) left--;
    while (beside(right + 1)) right++;
  }
  if (cols !== null && r.source !== "excel_table") {
    let [from, to] = [Math.max(left, cols[0]), Math.min(right, cols[1])];
    while (from > left && filled.has(from - 1)) from--;
    while (to < right && filled.has(to + 1)) to++;
    if (from <= to) [left, right] = [from, to];
  }
  const gaps = Array.from({ length: right - left + 1 }, (_, k) => left + k).filter((col) => !filled.has(col));
  return { r, heads: r.columns.filter((c) => c.col >= left && c.col <= right), left, right, gaps };
}

const fold = (s: string): string => s.replace(/\s+/gu, " ").trim().toLowerCase();

/** The column of a block a name gives: its heading, its letter, or the one heading the name is a word of. */
function columnOf(r: Columns, name: string): number | "two" | null {
  const want = fold(name.replace(/^"(.*)"$/u, "$1"));
  if (want === "") return null;
  const own = r.heads.filter((c) => fold(c.header ?? "") === want);
  if (own.length > 0) return own.length === 1 ? (own[0]?.col ?? null) : "two";
  const letter = /^(?:column )?([A-Z]{1,3})$/u.exec(name.trim().replace(/^column /iu, "column "))?.[1];
  const col = letter === undefined ? 0 : columnNumber(letter);
  if (col >= r.left && col <= r.right) return col;
  if (letter?.length === 1) return null;
  const escaped = want.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");
  const word = new RegExp(`(?<![\\p{L}\\p{N}])${escaped}(?![\\p{L}\\p{N}])`, "u");
  const near = r.heads.filter((c) => word.test(fold(c.header ?? "")));
  return near.length === 1 ? (near[0]?.col ?? null) : null;
}

/** One name with its direction; null where the block has no such column. */
function keyOf(r: Columns, text: string): Key | "two" | null {
  const whole = columnOf(r, text);
  if (whole === "two") return "two";
  if (whole !== null) return { col: whole, descending: false };
  const m = WAY.exec(text.trim());
  const col = m === null ? null : columnOf(r, m[1] ?? "");
  return typeof col === "number" ? { col, descending: m?.[2] !== undefined } : col;
}

/** The columns a line's words name in a block, or the name it has none for. */
function keysOf(r: Columns, by: string): readonly Key[] | { readonly name: string; readonly two: boolean } {
  const whole = keyOf(r, by);
  if (whole !== null && whole !== "two") return [whole];
  const parts: string[] = [];
  for (const part of by.split(THEN)) {
    const last = parts.length - 1;
    // `Net, largest first`: a direction alone is the name's before it.
    if (last >= 0 && WAY.exec(part.trim())?.[1]?.trim() === "") parts[last] += `, ${part}`;
    else parts.push(part);
  }
  const keys: Key[] = [];
  for (const p of parts) {
    const k = keyOf(r, p);
    if (k === null || k === "two") return { name: nameIn(p), two: k === "two" };
    keys.push(k);
  }
  return keys;
}
const nameIn = (part: string): string => (WAY.exec(part.trim())?.[1] ?? part).trim().replace(/^"(.*)"$/u, "$1");

const headingsOf = (r: Region): string =>
  r.columns.flatMap((c) => (c.header === null ? [] : [`${columnLetters(c.col)} ${c.header}`])).join(", ");

const TOTAL = /^(?:grand\s+|sub-?\s?)?totals?\b/iu;

/** What a row inside a block or right under it is, but for one more of the list. */
interface Divider {
  readonly row: number;
  readonly why: string;
  /** It adds up rows above it. */
  readonly adds: boolean;
}

/** Whether the row adds up others, heads them or is empty, so that it is none of the list's own; null for one of them. */
function dividerAt(sheet: SheetModel, model: WorkbookModel, { r, left, right }: Block, row: number): Divider | null {
  const filled = (n: number): readonly CellModel[] =>
    sheet.cells.row(n).filter((c) => c.at.col >= left && c.at.col <= right && isFilled(c));
  const cells = filled(row);
  const [first] = cells;
  if (first === undefined) return { row, why: `row ${row} is empty`, adds: false };
  const says = shownText(first, model).shown.trim();
  const above = { sheet, top: r.data.first, bottom: row - 1, left, right };
  const reads = cells.some((c) => refsIn(c.formula?.stored ?? "").some((k) => readOf(k, above, sheet.key) !== null));
  // A row of the list can be named "All Saints" or keep a running total: what adds up others is a total by both.
  const under = (r.totalRow !== null && row > r.totalRow) || filled(row - 1).length === 0;
  const adds = TOTAL.test(says) || (reads && (row === r.totalRow || TOTAL_LABEL.test(says) || under));
  if (adds) return { row, why: `row ${row}, "${says}", adds up others`, adds };
  const heads = cells.length === 1 && right > left && first.input.kind === "text" && first.at.col === left;
  return heads ? { row, why: `row ${row}, "${says}", heads others`, adds } : null;
}

/** The runs of rows between the rows `cut`. */
function runsOf(top: number, bottom: number, cut: readonly Divider[]): (readonly [number, number])[] {
  const ends = [top - 1, ...cut.map((c) => c.row), bottom + 1];
  return ends.flatMap((end, k) => {
    const [a, b] = [end + 1, (ends[k + 1] ?? 0) - 1];
    return b >= a ? [[a, b] as const] : [];
  });
}

/** The rows of a block a line sorts: those it names but the totals under them, or all; or the lines that sort each part. */
function rowsOf(sheet: SheetModel, model: WorkbookModel, b: Block, ask: SortAsked): readonly [number, number] | { readonly why: string } {
  const { r } = b;
  const at = (row: number): Divider | null => dividerAt(sheet, model, b, row);
  if (ask.rows !== null) {
    let [top, bottom] = [Math.max(ask.rows[0], r.headerRow === null ? r.range.top : r.data.first), ask.rows[1]];
    while (bottom > top && at(bottom)?.adds === true) bottom--;
    return [top, bottom];
  }
  const [top, bottom] = [r.data.first, r.range.bottom];
  const cut = Array.from({ length: Math.max(0, bottom - top + 1) }, (_, k) => at(top + k)).filter((d) => d !== null);
  const runs = runsOf(top, bottom, cut);
  return runs.length < 2 ? (runs[0] ?? [top, top - 1]) : { why: partsSaid(runs, cut, ask.by) };
}

/** Why a list in parts is not sorted whole, with the line for each part and, where no total is among them, for all. */
function partsSaid(runs: readonly (readonly [number, number])[], cut: readonly Divider[], by: string): string {
  const [first, last] = [runs[0]?.[0] ?? 0, runs.at(-1)?.[1] ?? 0];
  const inner = cut.filter((d) => d.row > first && d.row < last);
  const more = inner.length > 1 ? `, and so with ${inner.length - 1} more of the block's rows` : "";
  const line = ([a, z]: readonly [number, number]): string => `\`sort rows ${a} to ${z} by ${by}\``;
  const lines = runs.filter(([a, z]) => z > a).slice(0, 6).map(line);
  const each = lines.length > 1 ? `write a line for each part, ${lines.join(" and ")}` : `write ${lines.join("")}`;
  const whole = inner.some((d) => d.adds) ? "" : `${lines.length === 0 ? "write" : "; or, where they are one list,"} ${line([first, last])}`;
  return `${inner[0]?.why ?? ""}${more}, so a sort of them all would mix the parts: ${lines.length === 0 ? "" : each}${whole}`;
}

/** The sort of rows that make no block with headings: the cells they fill, by their letters. */
function plainRows(sheet: SheetModel, rows: readonly [number, number], by: string): SortFound {
  const cols: number[] = [];
  for (let row = rows[0]; row <= rows[1]; row++)
    for (const c of sheet.cells.row(row)) if (isFilled(c)) cols.push(c.at.col);
  const [left, right] = [Math.min(...cols), Math.max(...cols)];
  if (cols.length === 0) return { why: `rows ${rows[0]} to ${rows[1]} are empty` };
  const keys = keysOf({ heads: [], left, right }, by);
  return "name" in keys
    ? { why: `rows ${rows[0]} to ${rows[1]} stand under no headings ao reads: name the column by its letter, as \`sort rows ${rows[0]} to ${rows[1]} by ${columnLetters(left)}\`` }
    : { op: { op: "sort_rows", sheet: sheet.key, rows, cols: [left, right], by: keys } };
}

function inBlock(sheet: SheetModel, model: WorkbookModel, b: Block, ask: SortAsked, by: readonly Key[]): SortFound {
  const rows = rowsOf(sheet, model, b, ask);
  if ("why" in rows) return rows;
  if (rows[1] <= rows[0]) return { why: `the block holds ${rows[1] < rows[0] ? "no row" : "one row"} to sort` };
  return { op: { op: "sort_rows", sheet: sheet.key, rows, cols: [b.left, b.right], by } };
}

/** The lines that sort each of the blocks a name fits: by its rows, and by the column's letter where two stand side by side. */
function eachBlock(fit: readonly { readonly b: Block; readonly keys: readonly Key[] }[], ask: SortAsked): string {
  const [first] = fit;
  if (first !== undefined && fit.every(({ b }) => b.r.id === first.b.r.id)) {
    const cells = fit.map(({ b }) => `\`sort ${formatA1({ top: b.r.data.first, bottom: b.r.data.last, left: b.left, right: b.right }, null)} by ${ask.by}\``);
    return `${fit.length === 2 ? "two" : fit.length} columns are headed ${nameIn(ask.by)}: write ${cells.join(" or ")}`;
  }
  const beside = fit.some((x, k) =>
    fit.some((y, n) => n > k && x.b.r.data.first <= y.b.r.data.last && y.b.r.data.first <= x.b.r.data.last),
  );
  const lines = fit.map(({ b, keys }) => {
    const by = keys.map((k) => `${columnLetters(k.col)}${k.descending ? " descending" : ""}`).join(", then ");
    return `\`sort rows ${b.r.data.first} to ${b.r.data.last} by ${beside ? by : ask.by}\``;
  });
  return `${fit.length} blocks have that column: write ${lines.join(" or ")}`;
}

/** The sort a line asks for on the sheet as it is now, or what to write in its place; its rows as numbered now. */
export function sortFound(model: WorkbookModel, key: SheetKey, ask: SortAsked): SortFound {
  const sheet = model.sheets.find((s) => s.key === key);
  if (sheet === undefined) return { why: "the book holds no such sheet" };
  const { rows } = ask;
  const meets = (r: Region): boolean =>
    rows === null ? r.source !== "form" && r.headerRow !== null : r.range.top <= rows[1] && r.range.bottom >= rows[0];
  const all = regionsOf(sheet, model);
  // Of lists side by side the one whose column the line names is sorted, and the others stay as they stand.
  const blocks = all.filter(meets).flatMap((r) => {
    const lists = ask.cols === null ? listsIn(sheet, model, r) : [];
    return lists.length === 0 ? [blockOf(sheet, r, all, ask.cols)] : lists.map((l) => blockOf(sheet, narrowed(r, [l]), all, [l.left, l.right]));
  });
  if (rows !== null && blocks.every(({ r }) => r.headerRow === null)) return plainRows(sheet, rows, ask.by);
  const read = blocks.map((b) => ({ b, keys: keysOf(b, ask.by) }));
  const fit = read.flatMap(({ b, keys }) => ("name" in keys ? [] : [{ b, keys }]));
  const [one, other] = fit;
  if (one !== undefined) return other === undefined ? inBlock(sheet, model, one.b, ask, one.keys) : { why: eachBlock(fit, ask) };
  const [miss] = read.flatMap(({ b, keys }) => ("name" in keys ? [{ b, ...keys }] : []));
  if (miss === undefined)
    return { why: `the sheet holds no block of rows under headings: \`${lettered(sheet, model, ask)}\` names the rows and the column's letter` };
  if (miss.two) return { why: twoHeads(miss.b, miss.name, ask.by) };
  const heads = blocks.map(({ r }) => `rows ${r.data.first} to ${r.data.last} have ${headingsOf(r)}`).join("; ");
  return { why: `no column is headed ${miss.name}: ${heads}` };
}

/** The line for rows ao reads as no block: those under the cell that holds the column's name, or under the first row. */
function lettered(sheet: SheetModel, model: WorkbookModel, { by }: SortAsked): string {
  const want = fold(nameIn(by));
  const cells = sheet.cells.rowNumbers().flatMap((r) => sheet.cells.row(r).filter(isFilled));
  const head = cells.find((c) => fold(shownText(c, model).shown) === want) ?? cells[0];
  const last = cells.at(-1)?.at.row ?? 0;
  if (head === undefined || last < head.at.row + 2) return "sort rows 3 to 12 by B";
  return `sort rows ${head.at.row + 1} to ${last} by ${columnLetters(head.at.col)}`;
}

/** Two columns of one heading: each list by itself where an empty column parts them, else the letter of one. */
function twoHeads(b: Block, name: string, by: string): string {
  const cols = b.heads.filter((c) => fold(c.header ?? "") === fold(name)).map((c) => c.col);
  const sides = cols.map((col) => {
    const left = Math.max(b.left, ...b.gaps.filter((g) => g < col).map((g) => g + 1));
    const right = Math.min(b.right, ...b.gaps.filter((g) => g > col).map((g) => g - 1));
    return formatA1({ top: b.r.data.first, bottom: b.r.data.last, left, right }, null);
  });
  const said = `two columns are headed ${name}: `;
  return new Set(sides).size === cols.length
    ? `${said}write ${sides.map((side) => `\`sort ${side} by ${by}\``).join(" or ")}`
    : `${said}name one by its letter, as \`sort by ${columnLetters(cols[0] ?? b.left)}\``;
}
