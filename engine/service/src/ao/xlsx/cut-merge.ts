// A title in cells merged across columns too narrow for it. Unmerged it would run on over the empty cells beside it;
// merged it is cut off at the last one's edge, and a number or a date there shows ###. What it needs is measured
// against the merged columns together, as wide as Excel for Windows and LibreOffice print them, the narrowest. The
// receipt names the cell and the three ways out: wider columns, a wrap, or a merge over the next column too. On a sheet
// the save made the columns no line gave a width are made wide enough.
import { WIDEST_COLUMN } from "@agentic-office/contracts";
import { columnLetters, columnNumber, formatA1, type Area } from "@agentic-office/types";
import { nearFace } from "../../core/fit/near.ts";
import { columnPoints, NARROW_DIGIT_PX, textPoints } from "../../core/printing/index.ts";
import { INDENT_STEP, isFilled, standInOf, valueOf, type StandIn } from "../../core/regions/index.ts";
import { shownText } from "../../core/regions/shown.ts";
import { wrappedNeed } from "../../core/sheet-ops/row-heights.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { atWidths, widthOf } from "./at-widths.ts";
import { IN_FOLDER, runWords, type ColumnRun, type NotWhole, type Ways } from "./cut.ts";
import type { SheetEdit } from "./edits.ts";
import { widthCost } from "./width-cost.ts";

/** Points a character of a column's width prints at where columns print narrowest. */
const CHAR_PT = NARROW_DIGIT_PX * 0.75;
/** Characters left past the text by a width set for it. */
const MARGIN = 1;
/** Times their width the merged columns are widened for a title before that spoils the table under it. */
const SPOILS = 1.5;
/** The columns past a merge it may be told to take too. */
const NEXT = 3;
/** Cells named one by one in a look; past this many the rest are counted. */
const NAMED = 6;

/** Merged cells whose text print cuts off, or whose number shows ###. */
export interface MergeCut {
  readonly sheet: SheetModel;
  readonly cell: CellModel;
  readonly area: Area;
  /** Its value is a number or a date, which shows ### and does not wrap. */
  readonly hashes: boolean;
  /** What its text needs and what its columns have, in characters of a column's width. */
  readonly need: number;
  readonly width: number;
  /** What measured its text, where ao has no widths of its face. */
  readonly standIn: StandIn | null;
}

const a1 = (c: CellModel): string => formatA1({ top: c.at.row, bottom: c.at.row, left: c.at.col, right: c.at.col }, null);
const colsOf = (s: SheetModel, a: Area): number[] =>
  Array.from({ length: a.right - a.left + 1 }, (_, k) => a.left + k).filter((col) => s.cols.get(col)?.hidden !== true);
const roomOf = (s: SheetModel, cols: readonly number[]): number =>
  cols.reduce((n, col) => n + columnPoints(s, col, NARROW_DIGIT_PX), 0) / CHAR_PT;

/** What an anchor's shown value needs in one line; null for one that wraps, stands turned, is empty or drops digits to fit. */
function needOf(model: WorkbookModel, c: CellModel): { readonly need: number; readonly hashes: boolean } | null {
  const v = valueOf(c);
  const cls = model.styles.classOf(c.xf);
  const kind = cls?.numberFormat.kind ?? "general";
  const text = shownText(c, model).shown;
  const hashes = v?.kind === "number";
  if (v === null || text.trim() === "" || (cls?.align.rotation ?? 0) !== 0) return null;
  if (hashes ? kind === "general" || kind === "text" : cls?.align.wrap === true) return null;
  if (["fill", "justify", "distributed"].includes(cls?.align.horizontal ?? "")) return null;
  const { least } = nearFace(cls?.font.name ?? "Calibri", cls?.font.bold ?? false, cls?.font.italic ?? false);
  return { need: (textPoints(model, c, text) * (hashes ? 1 : least)) / CHAR_PT + (cls?.align.indent ?? 0) * INDENT_STEP, hashes };
}

/** The merged cells of a sheet whose value print does not show whole, from the top. */
export function mergeCuts(model: WorkbookModel, sheet: SheetModel): MergeCut[] {
  if (sheet.kind !== "worksheet") return [];
  return sheet.merges.flatMap((area) => {
    const cell = sheet.cells.get(area.top, area.left);
    const n = area.left === area.right || cell === undefined || sheet.rows.get(area.top)?.hidden === true ? null : needOf(model, cell);
    const width = roomOf(sheet, colsOf(sheet, area));
    if (cell === undefined || n === null || width === 0 || n.need <= width) return [];
    return [{ sheet, cell, area, ...n, width, standIn: standInOf(model, cell.xf) }];
  }).toSorted((a, b) => a.area.top - b.area.top || a.area.left - b.area.left);
}

/** The columns' widths grown alike until they take `need`; null where one would be wider than a column can be. */
function grown(s: SheetModel, cols: readonly number[], need: number): ReadonlyMap<number, number> | null {
  const by = (need + MARGIN) / roomOf(s, cols);
  const out = new Map(cols.map((col) => [col, Math.ceil(widthOf(s, col) * by)] as const));
  return [...out.values()].some((w) => w > WIDEST_COLUMN) ? null : out;
}

/** Widths as runs of columns that have one. */
function runsOf(sizes: ReadonlyMap<number, number>): ColumnRun[] {
  const runs: { first: number; last: number; width: number }[] = [];
  for (const [col, width] of sizes) {
    const up = runs.at(-1);
    if (up?.width === width && up.last + 1 === col) up.last = col;
    else runs.push({ first: col, last: col, width });
  }
  return runs;
}

/** The range that takes in the empty columns right after a merge until its text shows whole; null where they are not free. */
function wider({ sheet, area, need }: MergeCut): Area | null {
  const free = (col: number): boolean => {
    for (let row = area.top; row <= area.bottom; row++) {
      if (isFilled(sheet.cells.get(row, col))) return false;
      if (sheet.merges.some((m) => row >= m.top && row <= m.bottom && col >= m.left && col <= m.right)) return false;
    }
    return true;
  };
  for (let right = area.right + 1; right <= area.right + NEXT && free(right); right++)
    if (roomOf(sheet, colsOf(sheet, { ...area, right })) >= need) return { ...area, right };
  return null;
}

/** What the widths cost the sheet's print: ", as …"; "" for nothing. */
function costSaid(model: WorkbookModel, s: SheetModel, sizes: ReadonlyMap<number, number>): string {
  const costs = widthCost(model, s, sizes);
  return costs === null ? "" : `, as ${runWords(runsOf(sizes))} ${costs.prints} the sheet ${costs.how}`;
}

/** "wrap it", and the height that shows its lines, which Excel gives no row for merged cells. */
function wrapSaid(model: WorkbookModel, { sheet, cell, area }: MergeCut, ways: Ways): string {
  const usual = sheet.defaultHeight ?? 15;
  const rows = Array.from({ length: area.bottom - area.top + 1 }, (_, k) => sheet.rows.get(area.top + k)?.size ?? usual);
  const above = rows.slice(0, -1).reduce((n, h) => n + h, 0);
  const to = Math.ceil((wrappedNeed(model, sheet, cell, new Map())?.given ?? 0) - above);
  return ways.fitsMerged || to <= (rows.at(-1) ?? 0) ? "wrap it" : `wrap it and make row ${area.bottom} ${to} points high`;
}

const round = (n: number): number => Math.round(n * 10) / 10;

/** A merge's value that is not seen whole: the cell, what is seen of it, and what shows it. */
export function mergeSaid(model: WorkbookModel, x: MergeCut, ways: Ways): NotWhole {
  const { sheet, cell, area, hashes, need, width } = x;
  const cols = `${columnLetters(area.left)}:${columnLetters(area.right)}`;
  const sizes = grown(sheet, colsOf(sheet, area), need);
  const cost = sizes === null ? "" : costSaid(model, sheet, sizes);
  const wide = sizes === null ? [] : [ways.widths(runsOf(sizes))];
  const wrap = wrapSaid(model, x, ways);
  const over = wider(x);
  const past = over === null ? [] : [area.right + 1 === over.right ? columnLetters(over.right) : `${columnLetters(area.right + 1)}:${columnLetters(over.right)}`];
  const more = past.map((c) => `merge it over ${c} too, \`merge ${formatA1(over ?? area, null)}\``);
  const spoils = need + MARGIN > width * SPOILS || cost !== "";
  const how = hashes ? [...wide, ...more, "give it a shorter number format"] : spoils ? [`${wrap}${cost}`, ...more] : [...wide, wrap, ...more];
  return {
    cells: a1(cell),
    seen: `shows ${hashes ? "###, not its value" : "its text cut off"}: it is about ${round(need)} wide, and ${cols}, over which it is merged, ${round(width)} together`,
    how: how.join(", or "),
  };
}

export function mergeLine(model: WorkbookModel, x: MergeCut): string {
  const { cells, seen, how } = mergeSaid(model, x, IN_FOLDER);
  return `${x.sheet.name} ${cells} ${seen}: ${how}`;
}

/** The merged cells not seen whole since a save: those that were before it, with the same text and room, are left out. */
export function mergeCutsNew(before: WorkbookModel, after: WorkbookModel): MergeCut[] {
  return after.sheets.flatMap((s) => {
    const was = before.sheets.find((b) => b.key === s.key);
    const had = was === undefined ? [] : mergeCuts(before, was);
    const text = (m: WorkbookModel, x: MergeCut): string => shownText(x.cell, m).shown;
    const stood = (x: MergeCut): boolean => had.some((h) => text(before, h) === text(after, x) && h.need - h.width >= x.need - x.width - MARGIN / 2);
    return mergeCuts(after, s).filter((x) => !stood(x));
  });
}

/** A look's line of a sheet's merged cells whose value its pages do not show whole; null for none. */
export function mergeNote(model: WorkbookModel, s: SheetModel): string | null {
  const cuts = mergeCuts(model, s);
  if (cuts.length === 0) return null;
  const named = cuts.slice(0, NAMED).map((x) => {
    const { cells, seen, how } = mergeSaid(model, x, IN_FOLDER);
    return `${cells} ${seen}: ${how}`;
  });
  return `sheet ${JSON.stringify(s.name)}: ${named.join("; ")}${cuts.length > NAMED ? `; and ${cuts.length - NAMED} more merged cells` : ""}`;
}

type Look = Extract<SheetEdit, { kind: "look" }>;

/**
 * The widths that show whole the titles merged over columns of a sheet the save made, those of `set`, which a line gives,
 * left as they are; none for a title that would spoil the columns, which the receipt names. `edits`: the looks the save
 * is about to give the sheet, whose widths count.
 */
export function mergeWidths(
  model: WorkbookModel,
  s: SheetModel,
  set: ReadonlySet<number>,
  edits: readonly Look[],
): { readonly edits: Look[]; readonly said: string[] } {
  const given = new Map<number, number>();
  for (const { target } of edits) {
    const col = /^([A-Z]+)1:\1\d*$/u.exec(target.range)?.[1];
    if (col !== undefined && typeof target.width === "number") given.set(columnNumber(col), target.width);
  }
  const wide = new Map<number, number>();
  const cells: string[] = [];
  let now = atWidths(s, given);
  for (const x of mergeCuts(model, now)) {
    const cols = colsOf(now, x.area);
    const free = cols.filter((c) => !set.has(c));
    const room = roomOf(now, cols);
    if (x.need <= room || free.length === 0) continue;
    const sizes = grown(now, free, x.need - (room - roomOf(now, free)));
    if (sizes === null || [...sizes].some(([col, w]) => w > widthOf(now, col) * SPOILS)) continue;
    for (const [col, w] of sizes) wide.set(col, w);
    now = atWidths(now, sizes);
    cells.push(a1(x.cell));
  }
  if (cells.length === 0) return { edits: [], said: [] };
  const sorted = new Map([...wide].toSorted(([a], [b]) => a - b));
  const from = { file: "format.md", lines: [], before: "", after: "" };
  return {
    edits: [...sorted].map(([col, w]) => ({
      ...{ kind: "look", sheet: s.name, from: { ...from, after: `${columnLetters(col)} ${w}` } },
      target: { range: `${columnLetters(col)}1:${columnLetters(col)}1`, width: w },
    })),
    said: [`${s.name} columns ${runWords(runsOf(sorted))} wide, so that ${cells.slice(0, NAMED).join(", ")}, merged over them, ${cells.length === 1 ? "shows" : "show"} whole`],
  };
}
